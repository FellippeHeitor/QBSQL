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
    # QB64-PE rebuilds through make, which compares timestamps to the second:
    # code generated in the same second as the previous build can be skipped,
    # mixing the previous program into this one. Waiting a second avoids it.
    sleep 1
    (cd "$QB" && ./qb64pe -x "$ROOT/$1.bas" -o "$BIN/$(basename "$1")" > "$BIN/$(basename "$1").log" 2>&1) || {
        cat "$BIN/$(basename "$1").log"
        exit 1
    }
}

compile QBSQL
compile tests/qbsql-tests

echo
cd "$BIN"
"$BIN/qbsql-tests" || exit 1

echo
echo "QBSQL prompt"
rm -f prompt-demo.ini
# the prompt waits for input until EXIT; perl's alarm stops it if it hangs
out="$(perl -e 'alarm 10; exec @ARGV' "$BIN/QBSQL" <<'SQL'
CREATE DATABASE prompt-demo
CREATE TABLE Pets (
    id INT PRIMARY KEY AUTOINCREMENT,
    name TEXT,
    kind TEXT
)
INSERT INTO Pets (name, kind) VALUES ('Rex', 'dog'),
    ('Tom', 'cat')
SELECT * FROM Pets WHERE kind = 'cat' OR name = 'Nobody'
EXIT
SQL
)" && code=0 || code=$?
echo "$out" | sed 's/^/  | /'
fail=0
expect() { # expect <description> <condition result>
    if [ "$2" = 0 ]; then echo "  ok: $1"; else echo "  FAIL: $1"; fail=1; fi
}
expect "exits on EXIT" "$code"
echo "$out" | grep -q "^2  | Tom  | cat" && r=0 || r=1; expect "SELECT output" $r
echo "$out" | grep -q "3 columns defined" && r=0 || r=1; expect "multi-line CREATE TABLE" $r
echo "$out" | grep -q "2 records inserted" && r=0 || r=1; expect "multi-line INSERT" $r
[ -f prompt-demo.ini ] && r=0 || r=1; expect "database saved" $r
rm -f prompt-demo.ini
exit $fail
