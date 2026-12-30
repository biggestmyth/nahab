#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"
docker build -f Dockerfile.windows-builder -t death-proccer-windows-builder .
docker run --rm -v "$PWD:/src" death-proccer-windows-builder

printf '%s\n' "Build complete: dist/Death Opreator.exe"
