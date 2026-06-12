#!/bin/bash

# ============================================================
# Tests for prisma/add-migration.sh
#
# Uses a stub npx (placed at the front of PATH) to simulate
# `prisma migrate diff` and `prisma migrate resolve` without
# requiring a real database.
#
# Scenarios:
#   1. --create-only  : SQL generated, resolve NOT called
#   2. default         : SQL generated, resolve IS called
#   3. empty diff      : SQL empty → directory cleaned, non-zero exit
# ============================================================

# --- Minimal test framework ---
PASS_COUNT=0
FAIL_COUNT=0

GREEN='\033[0;32m'
RED='\033[0;31m'
BOLD='\033[1m'
NC='\033[0m'

pass() {
    PASS_COUNT=$((PASS_COUNT + 1))
    echo -e "  ${GREEN}✓${NC} $1"
}

fail() {
    FAIL_COUNT=$((FAIL_COUNT + 1))
    echo -e "  ${RED}✗${NC} $1"
}

assert_exit_code() {
    local actual="$1" expected="$2" msg="$3"
    if [ "$actual" -eq "$expected" ] 2>/dev/null; then
        pass "$msg"
    else
        fail "$msg (expected exit $expected, got $actual)"
    fi
}

assert_dir_exists() {
    if [ -d "$1" ]; then pass "$2"; else fail "$2 (dir '$1' missing)"; fi
}

assert_dir_not_exists() {
    if [ ! -d "$1" ]; then pass "$2"; else fail "$2 (dir '$1' should not exist)"; fi
}

assert_file_contains() {
    if grep -q "$2" "$1" 2>/dev/null; then
        pass "$3"
    else
        fail "$3 ('$1' missing '$2')"
    fi
}

assert_file_not_exists() {
    if [ ! -f "$1" ]; then pass "$2"; else fail "$2 (file '$1' should not exist)"; fi
}

assert_file_exists() {
    if [ -f "$1" ]; then pass "$2"; else fail "$2 (file '$1' missing)"; fi
}

# --- Setup helpers ---

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
WORKSPACE=""

setup() {
    WORKSPACE=$(mktemp -d)
    mkdir -p "$WORKSPACE/prisma/migrations"
    mkdir -p "$WORKSPACE/prisma/schema"
    mkdir -p "$WORKSPACE/bin"
}

teardown() {
    [ -n "$WORKSPACE" ] && rm -rf "$WORKSPACE"
}

# Create a stub npx in $WORKSPACE/bin.
# $1 = stdout content for `prisma migrate diff`
# $2 = exit code for `prisma migrate diff` (default 0)
create_stub_npx() {
    local diff_output="$1"
    local diff_exit="${2:-0}"
    cat > "$WORKSPACE/bin/npx" << STUB
#!/bin/bash
if [ "\$1" = "prisma" ] && [ "\$2" = "migrate" ] && [ "\$3" = "diff" ]; then
    printf '%s\n' "$diff_output"
    exit $diff_exit
fi
if [ "\$1" = "prisma" ] && [ "\$2" = "migrate" ] && [ "\$3" = "resolve" ]; then
    touch "$WORKSPACE/.resolve_called"
    exit 0
fi
echo "stub npx: unhandled command: \$*" >&2
exit 1
STUB
    chmod +x "$WORKSPACE/bin/npx"
}

# Run add-migration.sh inside the workspace with the stub npx.
# Prints nothing extra; returns the script's exit code.
run_script() {
    local code=0
    (
        cd "$WORKSPACE"
        PATH="$WORKSPACE/bin:$PATH" bash "$SCRIPT_DIR/add-migration.sh" "$@"
    ) || code=$?
    return $code
}

# Compute the migration directory name the same way the script does.
migration_dir_for() {
    echo "$WORKSPACE/prisma/migrations/$(date +%Y%m%d)000000_$1"
}

# ============================================================
# Test 1: --create-only generates SQL but skips resolve
# ============================================================
test_create_only() {
    echo -e "\n${BOLD}Test 1: --create-only skips resolve${NC}"
    setup
    create_stub_npx "CREATE TABLE items (id SERIAL PRIMARY KEY);" 0

    local exit_code=0
    run_script --name add_items --user testuser --create-only || exit_code=$?

    local mdir
    mdir=$(migration_dir_for add_items)

    assert_exit_code "$exit_code" 0 "exits with 0"
    assert_dir_exists "$mdir" "migration directory created"
    assert_file_contains "$mdir/migration.sql" "CREATE TABLE" "migration.sql has SQL content"
    assert_file_not_exists "$WORKSPACE/.resolve_called" "prisma migrate resolve was NOT called"

    teardown
}

# ============================================================
# Test 2: default mode generates SQL and calls resolve
# ============================================================
test_default_applies() {
    echo -e "\n${BOLD}Test 2: default mode calls resolve${NC}"
    setup
    create_stub_npx "ALTER TABLE users ADD COLUMN email TEXT;" 0

    local exit_code=0
    run_script --name add_email --user testuser || exit_code=$?

    local mdir
    mdir=$(migration_dir_for add_email)

    assert_exit_code "$exit_code" 0 "exits with 0"
    assert_dir_exists "$mdir" "migration directory created"
    assert_file_contains "$mdir/migration.sql" "ALTER TABLE" "migration.sql has SQL content"
    assert_file_exists "$WORKSPACE/.resolve_called" "prisma migrate resolve WAS called"

    teardown
}

# ============================================================
# Test 3: empty diff cleans up and exits non-zero
# ============================================================
test_empty_diff() {
    echo -e "\n${BOLD}Test 3: empty diff → cleanup + non-zero exit${NC}"
    setup
    create_stub_npx "" 0

    local exit_code=0
    run_script --name empty_change --user testuser || exit_code=$?

    local mdir
    mdir=$(migration_dir_for empty_change)

    if [ "$exit_code" -ne 0 ]; then
        pass "exits with non-zero ($exit_code)"
    else
        fail "expected non-zero exit, got 0"
    fi
    assert_dir_not_exists "$mdir" "migration directory was cleaned up"

    teardown
}

# ============================================================
# Run all tests
# ============================================================
echo "Running add-migration.sh tests..."

test_create_only
test_default_applies
test_empty_diff

echo ""
echo "--------------------------------"
TOTAL=$((PASS_COUNT + FAIL_COUNT))
echo -e "Results: ${GREEN}${PASS_COUNT} passed${NC}, ${RED}${FAIL_COUNT} failed${NC}, ${TOTAL} total"

if [ "$FAIL_COUNT" -gt 0 ]; then
    exit 1
fi
echo "All tests passed!"
