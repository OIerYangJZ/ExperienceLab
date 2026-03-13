#!/bin/zsh

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

if ! command -v go >/dev/null 2>&1; then
  echo "未找到 go，请先安装 Go。"
  exit 1
fi

DIST_DIR="$SCRIPT_DIR/dist"
MAC_BINARY_DIR="$DIST_DIR/macos"
WIN_BINARY_DIR="$DIST_DIR/windows"
WIN_PACKAGE_DIR="$DIST_DIR/physics-lab-workbench-windows"
WIN_ZIP_PATH="$DIST_DIR/physics-lab-workbench-windows.zip"
APP_DIR="$DIST_DIR/大物实验可视化工作台.app"
APP_CONTENTS_DIR="$APP_DIR/Contents"
APP_MACOS_DIR="$APP_CONTENTS_DIR/MacOS"
APP_RESOURCES_DIR="$APP_CONTENTS_DIR/Resources"
BUILD_CACHE_DIR="$SCRIPT_DIR/.build-cache/go-build"
ICON_SOURCE="$SCRIPT_DIR/icon.png"
APP_ICON_PATH="$APP_RESOURCES_DIR/app-icon.icns"
WIN_ICON_PATH="$WIN_PACKAGE_DIR/icon.ico"
WIN_RSRC_PATH="$SCRIPT_DIR/zz_icon_windows_amd64.syso"
HOST_GOARCH="$(go env GOARCH)"

trap 'rm -f "$WIN_RSRC_PATH"' EXIT

mkdir -p "$MAC_BINARY_DIR"
mkdir -p "$WIN_BINARY_DIR"
mkdir -p "$WIN_PACKAGE_DIR"
mkdir -p "$APP_MACOS_DIR"
mkdir -p "$APP_RESOURCES_DIR"
mkdir -p "$BUILD_CACHE_DIR"

export GOCACHE="$BUILD_CACHE_DIR"

if [[ -f "$ICON_SOURCE" ]]; then
  python3 - "$ICON_SOURCE" "$APP_ICON_PATH" "$WIN_ICON_PATH" <<'PY'
import sys
from pathlib import Path
from PIL import Image

source_path = Path(sys.argv[1])
icns_path = Path(sys.argv[2])
ico_path = Path(sys.argv[3])

image = Image.open(source_path).convert("RGBA")
edge = max(image.size)
canvas = Image.new("RGBA", (edge, edge), (0, 0, 0, 0))
offset = ((edge - image.width) // 2, (edge - image.height) // 2)
canvas.paste(image, offset, image)

canvas.save(
    icns_path,
    format="ICNS",
    sizes=[(16, 16), (32, 32), (64, 64), (128, 128), (256, 256), (512, 512), (1024, 1024)],
)
canvas.save(
    ico_path,
    format="ICO",
    sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
)
PY
fi

CGO_ENABLED=0 GOOS=darwin GOARCH="$HOST_GOARCH" go build -trimpath -ldflags="-s -w" -o "$MAC_BINARY_DIR/physics-lab-workbench" .

if [[ -f "$WIN_ICON_PATH" ]]; then
  RSRC_BIN="$(command -v rsrc || true)"
  if [[ -z "$RSRC_BIN" ]]; then
    RSRC_BIN="$(go env GOPATH)/bin/rsrc"
  fi
  if [[ ! -x "$RSRC_BIN" ]]; then
    echo "未找到 rsrc，无法把图标嵌入 Windows exe。"
    exit 1
  fi
  "$RSRC_BIN" -ico "$WIN_ICON_PATH" -arch amd64 -o "$WIN_RSRC_PATH"
fi

CGO_ENABLED=0 GOOS=windows GOARCH=amd64 go build -trimpath -ldflags="-s -w -H=windowsgui" -o "$WIN_BINARY_DIR/physics-lab-workbench.exe" .

cp "$MAC_BINARY_DIR/physics-lab-workbench" "$APP_MACOS_DIR/physics-lab-workbench"
cp "$SCRIPT_DIR/packaging/macos/Info.plist" "$APP_CONTENTS_DIR/Info.plist"
cp "$WIN_BINARY_DIR/physics-lab-workbench.exe" "$WIN_PACKAGE_DIR/physics-lab-workbench.exe"
cp "$SCRIPT_DIR/packaging/windows/README.txt" "$WIN_PACKAGE_DIR/README.txt"
COPYFILE_DISABLE=1 ditto -c -k --norsrc --keepParent "$WIN_PACKAGE_DIR" "$WIN_ZIP_PATH"

echo
echo "构建完成："
echo "macOS app: $APP_DIR"
echo "Windows exe: $WIN_BINARY_DIR/physics-lab-workbench.exe"
echo "Windows zip: $WIN_ZIP_PATH"
