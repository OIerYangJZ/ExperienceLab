package main

import (
	"context"
	"embed"
	"errors"
	"flag"
	"fmt"
	"io"
	"io/fs"
	"net"
	"net/http"
	"os"
	"os/exec"
	"os/signal"
	"path/filepath"
	"runtime"
	"strings"
	"sync"
	"syscall"
	"time"
)

//go:embed index.html styles.css app.js vendor/mathjax/tex-svg.js
var embeddedAssets embed.FS

const (
	defaultHost       = "127.0.0.1"
	defaultPort       = 8000
	defaultMaxTries   = 20
	defaultIdleWindow = 2 * time.Minute
)

type activityTracker struct {
	mu         sync.RWMutex
	lastActive time.Time
}

func newActivityTracker() *activityTracker {
	return &activityTracker{lastActive: time.Now()}
}

func (tracker *activityTracker) Touch() {
	tracker.mu.Lock()
	tracker.lastActive = time.Now()
	tracker.mu.Unlock()
}

func (tracker *activityTracker) LastActive() time.Time {
	tracker.mu.RLock()
	defer tracker.mu.RUnlock()
	return tracker.lastActive
}

type trackedHandler struct {
	next    http.Handler
	tracker *activityTracker
}

func (handler trackedHandler) ServeHTTP(writer http.ResponseWriter, request *http.Request) {
	handler.tracker.Touch()
	handler.next.ServeHTTP(writer, request)
}

func main() {
	host := flag.String("host", defaultHost, "Bind host")
	port := flag.Int("port", defaultPort, "Preferred bind port")
	openBrowser := flag.Bool("open", true, "Open the browser automatically")
	idleTimeout := flag.Duration("idle-timeout", defaultIdleWindow, "Stop the embedded server after this much idle time (0 disables auto-stop)")
	flag.Parse()

	url, listener, alreadyRunning, err := resolveServerURL(*host, *port, defaultMaxTries)
	if err != nil {
		fmt.Fprintf(os.Stderr, "Failed to prepare launcher: %v\n", err)
		os.Exit(1)
	}

	if alreadyRunning {
		if *openBrowser {
			_ = openURL(url)
		}
		return
	}

	if listener == nil {
		fmt.Fprintln(os.Stderr, "Launcher could not acquire a listening socket.")
		os.Exit(1)
	}

	server, tracker, err := newEmbeddedServer(listener)
	if err != nil {
		fmt.Fprintf(os.Stderr, "Failed to start embedded server: %v\n", err)
		os.Exit(1)
	}

	if *openBrowser {
		_ = openURL(url)
	}

	if *idleTimeout <= 0 {
		waitForShutdown(server)
		return
	}

	waitForIdleShutdown(server, tracker, *idleTimeout)
}

func resolveServerURL(host string, preferredPort int, maxTries int) (string, net.Listener, bool, error) {
	for candidate := preferredPort; candidate < preferredPort+maxTries; candidate++ {
		url := fmt.Sprintf("http://%s:%d/index.html", host, candidate)
		running, err := isWorkbenchAlreadyRunning(url)
		if err == nil && running {
			return url, nil, true, nil
		}

		listener, listenErr := net.Listen("tcp", fmt.Sprintf("%s:%d", host, candidate))
		if listenErr == nil {
			return url, listener, false, nil
		}
	}

	return "", nil, false, fmt.Errorf("unable to bind %s:%d-%d", host, preferredPort, preferredPort+maxTries-1)
}

func isWorkbenchAlreadyRunning(url string) (bool, error) {
	client := &http.Client{Timeout: 400 * time.Millisecond}
	response, err := client.Get(url)
	if err != nil {
		return false, err
	}
	defer response.Body.Close()

	if response.StatusCode != http.StatusOK {
		return false, fmt.Errorf("unexpected status %d", response.StatusCode)
	}

	body, err := io.ReadAll(io.LimitReader(response.Body, 4096))
	if err != nil {
		return false, err
	}

	return strings.Contains(string(body), "大物实验可视化工作台"), nil
}

func newEmbeddedServer(listener net.Listener) (*http.Server, *activityTracker, error) {
	assets, err := fs.Sub(embeddedAssets, ".")
	if err != nil {
		return nil, nil, err
	}

	tracker := newActivityTracker()
	fileServer := http.FileServer(http.FS(assets))
	mux := http.NewServeMux()
	mux.HandleFunc("/", func(writer http.ResponseWriter, request *http.Request) {
		if request.URL.Path == "/" || request.URL.Path == "/index.html" {
			serveEmbeddedFile(writer, request, assets, "index.html")
			return
		}

		fileServer.ServeHTTP(writer, request)
	})
	mux.HandleFunc("/healthz", func(writer http.ResponseWriter, request *http.Request) {
		tracker.Touch()
		writer.WriteHeader(http.StatusOK)
		_, _ = writer.Write([]byte("ok"))
	})

	server := &http.Server{
		Handler: trackedHandler{
			next:    mux,
			tracker: tracker,
		},
	}

	go func() {
		if err := server.Serve(listener); err != nil && !errors.Is(err, http.ErrServerClosed) {
			fmt.Fprintf(os.Stderr, "Embedded server exited unexpectedly: %v\n", err)
		}
	}()

	server.RegisterOnShutdown(func() {
		_ = listener.Close()
	})

	server.ConnState = func(net.Conn, http.ConnState) {
		tracker.Touch()
	}
	server.BaseContext = func(net.Listener) context.Context {
		return context.Background()
	}

	return server, tracker, nil
}

func serveEmbeddedFile(writer http.ResponseWriter, request *http.Request, assets fs.FS, name string) {
	content, err := fs.ReadFile(assets, name)
	if err != nil {
		http.NotFound(writer, request)
		return
	}

	if contentType := mimeTypeByExtension(name); contentType != "" {
		writer.Header().Set("Content-Type", contentType)
	}
	writer.Header().Set("Content-Length", fmt.Sprintf("%d", len(content)))
	writer.WriteHeader(http.StatusOK)
	_, _ = writer.Write(content)
}

func mimeTypeByExtension(name string) string {
	switch strings.ToLower(filepath.Ext(name)) {
	case ".html":
		return "text/html; charset=utf-8"
	case ".css":
		return "text/css; charset=utf-8"
	case ".js":
		return "application/javascript; charset=utf-8"
	default:
		return ""
	}
}

func waitForIdleShutdown(server *http.Server, tracker *activityTracker, idleTimeout time.Duration) {
	if tracker == nil {
		waitForShutdown(server)
		return
	}

	ticker := time.NewTicker(3 * time.Second)
	defer ticker.Stop()

	for range ticker.C {
		if time.Since(tracker.LastActive()) < idleTimeout {
			continue
		}

		shutdownContext, cancel := context.WithTimeout(context.Background(), 3*time.Second)
		_ = server.Shutdown(shutdownContext)
		cancel()
		return
	}
}

func waitForShutdown(server *http.Server) {
	shutdownContext, stop := signal.NotifyContext(context.Background(), os.Interrupt, syscall.SIGTERM)
	defer stop()
	<-shutdownContext.Done()

	closeContext, cancel := context.WithTimeout(context.Background(), 3*time.Second)
	defer cancel()
	_ = server.Shutdown(closeContext)
}

func openURL(url string) error {
	var command *exec.Cmd

	switch runtime.GOOS {
	case "darwin":
		command = exec.Command("open", url)
	case "windows":
		command = exec.Command("rundll32", "url.dll,FileProtocolHandler", url)
	default:
		command = exec.Command("xdg-open", url)
	}

	return command.Start()
}
