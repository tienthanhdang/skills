#!/bin/bash
# Installs the official @officecli/officecli npm package, pinned to one version,
# in ~/.officecli-npm and prints the folder to add to PATH.
set -e
VERSION="1.0.167"
DIR="$HOME/.officecli-npm"
if [ ! -x "$DIR/node_modules/.bin/officecli" ]; then
  mkdir -p "$DIR"
  npm install --prefix "$DIR" --no-audit --no-fund "@officecli/officecli@$VERSION" >&2
fi
OFFICECLI_SKIP_UPDATE=1 "$DIR/node_modules/.bin/officecli" --version >&2
echo "$DIR/node_modules/.bin"
