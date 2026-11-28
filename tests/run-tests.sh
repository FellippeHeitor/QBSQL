#!/bin/sh
# Compiles QBSQL and runs the regression tests.
#
# Usage: tests/run-tests.sh [path-to-qb64pe-folder]
#        (defaults to $QB64PE, then ~/qb64pe)
set -e

QB="${1:-${QB64PE:-$HOME/qb64pe}}"
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
BIN="$ROOT/tests/_bin"
mkdir -p "$BIN"

compile() {
    echo "Compiling $1..."
    (cd "$QB" && ./qb64pe -x "$ROOT/$1.bas" -o "$BIN/$(basename "$1")" > "$BIN/$(basename "$1").log" 2>&1) || {
        cat "$BIN/$(basename "$1").log"
        exit 1
    }
}

compile QBSQL
compile tests/qbsql-tests

echo
cd "$BIN"
"$BIN/qbsql-tests"
