#!/usr/bin/env python3

from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from pathlib import Path
import argparse
import errno
import webbrowser


def bind_server(host: str, port: int, handler, max_tries: int = 20) -> tuple[ThreadingHTTPServer, int, bool]:
    if port == 0:
        server = ThreadingHTTPServer((host, 0), handler)
        return server, server.server_address[1], False

    for candidate in range(port, port + max_tries):
        try:
            server = ThreadingHTTPServer((host, candidate), handler)
            return server, candidate, candidate != port
        except OSError as exc:
            if exc.errno == errno.EADDRINUSE:
                continue
            raise

    raise RuntimeError(
        f"Unable to bind {host}:{port}. Tried ports {port}-{port + max_tries - 1}, all unavailable."
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Run the physics lab workbench locally.")
    parser.add_argument("--host", default="127.0.0.1", help="Bind host, default: 127.0.0.1")
    parser.add_argument("--port", type=int, default=8000, help="Bind port, default: 8000")
    parser.add_argument("--open", action="store_true", help="Open the browser automatically")
    args = parser.parse_args()

    root = Path(__file__).resolve().parent
    handler = lambda *handler_args, **handler_kwargs: SimpleHTTPRequestHandler(  # noqa: E731
        *handler_args,
        directory=str(root),
        **handler_kwargs,
    )

    server, actual_port, port_changed = bind_server(args.host, args.port, handler)
    url = f"http://{args.host}:{actual_port}/index.html"

    print(f"Serving {root}")
    if port_changed:
        print(f"Requested port {args.port} was busy, switched to {actual_port}")
    print(f"Open {url}")

    if args.open:
        webbrowser.open(url)

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nServer stopped.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
