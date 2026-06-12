#!/bin/bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
SCRIPT="$SCRIPT_DIR/add-migration.sh"

PASS=0
FAIL=0

fail() { echo "  FAIL: $1"; FAIL=$((FAIL + 1)); }
pass() { echo "  PASS: $1"; PASS=$((PASS + 1)); }

setup() {
    TMPDIR_ROOT="$(mktemp -d)"
    WORKDIR="$TMPDIR_ROOT/project"
    mkdir -p "$WORKDIR/prisma/migrations" "$WORKDIR/prisma/schema"

    # Stub npx
    STUB_BIN="$TMPDIR_ROOT/bin"
    mkdir -p "$STUB_BIN"
    RESOLVE_MARKER="$TMPDIR_ROOT/resolve_called"

    cat > "$STUB_BIN/npx" <<'STUB'
#!/bin/bash
if [[ "$1" == "prisma" && "$2" == "migrate" && "$3" == "diff" ]]; then
    printf '%s' "${STUB_NPX_DIFF_OUTPUT:-}"
    exit 0
fi
if [[ "$1" == "prisma" && "$2" == "migrate" && "$3" == "resolve" ]]; then
    touch "$STUB_NPX_RESOLVE_MARKER"
    exit 0
fi
echo "stub npx: unexpected call: $*" >&2
exit 1
STUB
    chmod +x "$STUB_BIN/npx"

    export PATH="$STUB_BIN:$PATH"
    export STUB_NPX_RESOLVE_MARKER="$RESOLVE_MARKER"
}

teardown() {
    rm -rf "$TMPDIR_ROOT"
}

# ---- Test 1: --create-only creates dir + SQL, does NOT resolve ----
test_create_only() {
    echo "Test 1: --create-only"
    setup
    export STUB_NPX_DIFF_OUTPUT="ALTER TABLE foo ADD COLUMN bar TEXT;"

    (cd "$WORKDIR" && bash "$SCRIPT" --name test_mig --user testuser --create-only)

    # Migration directory should exist
    local mig_dir
    mig_dir=$(find "$WORKDIR/prisma/migrations" -mindepth 1 -maxdepth 1 -type d | head -1)
    if [ -z "$mig_dir" ]; then
        fail "migration directory not created"
    else
        pass "migration directory created"
    fi

    # SQL file should contain the diff output
    if grep -q "ALTER TABLE foo" "$mig_dir/migration.sql" 2>/dev/null; then
        pass "migration.sql contains expected SQL"
    else
        fail "migration.sql missing or wrong content"
    fi

    # resolve should NOT have been called
    if [ -f "$RESOLVE_MARKER" ]; then
        fail "resolve was called in --create-only mode"
    else
        pass "resolve was not called"
    fi

    teardown
}

# ---- Test 2: without --create-only, resolve IS called ----
test_default_applies() {
    echo "Test 2: default (no --create-only)"
    setup
    export STUB_NPX_DIFF_OUTPUT="CREATE TABLE baz (id INT);"

    (cd "$WORKDIR" && bash "$SCRIPT" --name test_mig --user testuser)

    # Migration directory should exist
    local mig_dir
    mig_dir=$(find "$WORKDIR/prisma/migrations" -mindepth 1 -maxdepth 1 -type d | head -1)
    if [ -z "$mig_dir" ]; then
        fail "migration directory not created"
    else
        pass "migration directory created"
    fi

    # resolve SHOULD have been called
    if [ -f "$RESOLVE_MARKER" ]; then
        pass "resolve was called"
    else
        fail "resolve was not called"
    fi

    teardown
}

# ---- Test 3: empty diff removes directory and exits non-zero ----
test_empty_diff() {
    echo "Test 3: empty diff"
    setup
    export STUB_NPX_DIFF_OUTPUT=""

    local rc=0
    (cd "$WORKDIR" && bash "$SCRIPT" --name test_mig --user testuser --create-only) || rc=$?

    # Should exit non-zero
    if [ "$rc" -ne 0 ]; then
        pass "exited with non-zero status ($rc)"
    else
        fail "expected non-zero exit but got 0"
    fi

    # Migration directory should have been cleaned up
    local count
    count=$(find "$WORKDIR/prisma/migrations" -mindepth 1 -maxdepth 1 -type d | wc -l | tr -d ' ')
    if [ "$count" -eq 0 ]; then
        pass "migration directory was cleaned up"
    else
        fail "migration directory still exists"
    fi

    teardown
}

# Run all tests
echo "=== add-migration.sh tests ==="
test_create_only
test_default_applies
test_empty_diff

echo ""
echo "Results: $PASS passed, $FAIL failed"
[ "$FAIL" -eq 0 ]
