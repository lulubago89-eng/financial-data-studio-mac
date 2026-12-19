#!/bin/bash
# Ejecutar desde una Mac: bash COMPILAR_MAC.command
set -Eeuo pipefail
cd "$(dirname "$0")"
ROOT="$PWD"
if [ "$(uname -s)" != 'Darwin' ]; then
  echo 'Este compilador debe ejecutarse en macOS; no genera aplicaciones Mac desde Windows ni Linux.' >&2
  exit 1
fi
PYTHON_BIN="${PYTHON_BIN:-python3}"
command -v "$PYTHON_BIN" >/dev/null || { echo 'Instala Python 3.11 o 3.12 de https://www.python.org/downloads/macos/ y vuelve a intentar.' >&2; exit 1; }
"$PYTHON_BIN" - <<'PY'
import sys
if sys.version_info < (3,10):
    raise SystemExit('Necesitas Python 3.10 o posterior; se recomienda Python 3.11 o 3.12.')
try:
    import tkinter
    print('Python:',sys.version.split()[0], 'Tk:',tkinter.TkVersion)
except ImportError:
    raise SystemExit('Python no incluye Tkinter; utiliza una instalación de Python que lo incluya (por ejemplo, python.org).')
PY
ARCH="$("$PYTHON_BIN" -c 'import platform; print(platform.machine())')"
case "$ARCH" in
  arm64) LABEL='AppleSilicon';;
  x86_64) LABEL='Intel';;
  *) echo "Arquitectura no compatible: $ARCH" >&2; exit 1;;
esac
if [ "$ARCH" = 'x86_64' ] && [ "$(/usr/sbin/sysctl -n hw.optional.arm64 2>/dev/null || echo 0)" = '1' ]; then
  echo 'Aviso: Python se está ejecutando como Intel en una Mac Apple Silicon. El resultado será Intel, no arm64. Para compilar arm64 abre la Terminal nativa y usa Python arm64.'
fi
BUILD_DIR="$ROOT/.build-mac-$ARCH"
VENV="$BUILD_DIR/venv"
STAGE=''
cleanup() { if [ -n "$STAGE" ] && [ -d "$STAGE" ]; then rm -rf -- "$STAGE"; fi; }
trap cleanup EXIT
trap 'echo "Error en la línea $LINENO. No compartas un ZIP anterior sin verificarlo." >&2' ERR
mkdir -p "$BUILD_DIR"
"$PYTHON_BIN" -m venv "$VENV"
PY="$VENV/bin/python"
"$PY" -m pip install -r requirements.txt 'pyinstaller>=6.11,<7'
"$PY" pruebas.py
"$PY" -m PyInstaller --noconfirm --clean --onedir --windowed \
  --name FinancialDataStudio \
  --osx-bundle-identifier org.financialdatastudio.local \
  --target-arch "$ARCH" \
  --distpath "$BUILD_DIR/dist" --workpath "$BUILD_DIR/work" --specpath "$BUILD_DIR" \
  "$ROOT/financial_data_studio.py"
APP="$BUILD_DIR/dist/FinancialDataStudio.app"
[ -d "$APP" ] && [ -x "$APP/Contents/MacOS/FinancialDataStudio" ] || { echo 'No se encontró la aplicación compilada.' >&2; exit 1; }
/usr/bin/codesign --verify --deep --strict "$APP"
/usr/bin/file "$APP/Contents/MacOS/FinancialDataStudio"
STAGE="$(mktemp -d "${TMPDIR:-/tmp}/fds-mac.XXXXXXXX")"
FOLDER="$STAGE/FinancialDataStudio_Alumnos_Mac_$LABEL"
mkdir -p "$FOLDER"
/usr/bin/ditto "$APP" "$FOLDER/FinancialDataStudio.app"
cp LEEME_ALUMNOS_MAC.txt "$FOLDER/LEEME_ALUMNOS_MAC.txt"
printf '\nArquitectura de este paquete: %s (%s).\n' "$LABEL" "$ARCH" >> "$FOLDER/LEEME_ALUMNOS_MAC.txt"
ZIP="$ROOT/FinancialDataStudio_Alumnos_Mac_$LABEL.zip"
/usr/bin/ditto -c -k --sequesterRsrc --keepParent "$FOLDER" "$STAGE/entrega.zip"
/usr/bin/unzip -tq "$STAGE/entrega.zip"
mv -f "$STAGE/entrega.zip" "$ZIP"
echo ''
echo "Paquete creado: $ZIP"
echo "App local para tu prueba: $APP"
echo 'Antes de distribuir, abre la app con doble clic y pruébala también en otra Mac de la misma arquitectura que no tenga Python.'
echo 'Este paquete no tiene notarización de Apple. Si Gatekeeper o la institución lo bloquean, consulta a TI; no desactives la protección.'
