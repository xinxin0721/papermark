#!/bin/bash
#
# Tests for prisma/add-migration.sh argument parsing and validation.
# These tests verify the CLI/env resolution logic without running actual migrations.
#

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
SCRIPT="$SCRIPT_DIR/add-migration.sh"
PASS=0
FAIL=0

assert_output_contains() {
    local description="$1"
    local expected="$2"
    local actual="$3"
    if echo "$actual" | grep -qF "$expected"; then
        echo "  PASS: $description"
        PASS=$((PASS + 1))
    else
        echo "  FAIL: $description"
        echo "    expected to contain: $expected"
        echo "    actual output:       $actual"
        FAIL=$((FAIL + 1))
    fi
}

assert_output_not_contains() {
    local description="$1"
    local unexpected="$2"
    local actual="$3"
    if echo "$actual" | grep -qF "$unexpected"; then
        echo "  FAIL: $description"
        echo "    should NOT contain: $unexpected"
        echo "    actual output:      $actual"
        FAIL=$((FAIL + 1))
    else
        echo "  PASS: $description"
        PASS=$((PASS + 1))
    fi
}

assert_exit_code() {
    local description="$1"
    local expected="$2"
    local actual="$3"
    if [ "$actual" -eq "$expected" ]; then
        echo "  PASS: $description"
        PASS=$((PASS + 1))
    else
        echo "  FAIL: $description (expected exit $expected, got $actual)"
        FAIL=$((FAIL + 1))
    fi
}

# -----------------------------------------------------------
echo "=== Test 1: Missing --name ==="
output=$(bash "$SCRIPT" --user testuser 2>&1)
rc=$?
assert_exit_code "exits with code 1" 1 "$rc"
assert_output_contains "prints name error" "Please provide a migration name" "$output"

# -----------------------------------------------------------
echo "=== Test 2: Missing shadow URL and --user (no env) ==="
output=$(env -u POSTGRES_PRISMA_SHADOW_URL bash "$SCRIPT" --name test_migration 2>&1)
rc=$?
assert_exit_code "exits with code 1" 1 "$rc"
assert_output_contains "prints shadow URL error" "No shadow database URL provided" "$output"

# -----------------------------------------------------------
echo "=== Test 3: --user fallback constructs URL ==="
output=$(env -u POSTGRES_PRISMA_SHADOW_URL bash "$SCRIPT" --name test_migration --user myuser 2>&1)
rc=$?
assert_output_contains "reports --user source" "constructed from --user" "$output"
# Should NOT show the validation error
assert_output_not_contains "no shadow URL error" "No shadow database URL provided" "$output"

# -----------------------------------------------------------
echo "=== Test 4: POSTGRES_PRISMA_SHADOW_URL env var (no --user) ==="
output=$(POSTGRES_PRISMA_SHADOW_URL="postgresql://u:secret@remote:5432/db" \
    bash "$SCRIPT" --name test_migration 2>&1)
rc=$?
assert_output_contains "reports env var source" "POSTGRES_PRISMA_SHADOW_URL env var" "$output"
assert_output_not_contains "no shadow URL error" "No shadow database URL provided" "$output"

# -----------------------------------------------------------
echo "=== Test 5: Explicit --shadow-database-url (no --user) ==="
output=$(env -u POSTGRES_PRISMA_SHADOW_URL \
    bash "$SCRIPT" --name test_migration \
    --shadow-database-url "postgresql://admin:pass@host:5432/mydb" 2>&1)
rc=$?
assert_output_contains "reports CLI arg source" "from --shadow-database-url argument" "$output"
assert_output_not_contains "no shadow URL error" "No shadow database URL provided" "$output"

# -----------------------------------------------------------
echo "=== Test 6: --shadow-database-url takes priority over env var ==="
output=$(POSTGRES_PRISMA_SHADOW_URL="postgresql://env@host/db" \
    bash "$SCRIPT" --name test_migration \
    --shadow-database-url "postgresql://cli@host/db" 2>&1)
rc=$?
assert_output_contains "uses CLI arg, not env" "from --shadow-database-url argument" "$output"
assert_output_not_contains "does not use env" "POSTGRES_PRISMA_SHADOW_URL env var" "$output"

# -----------------------------------------------------------
echo "=== Test 7: --shadow-database-url takes priority over --user ==="
output=$(env -u POSTGRES_PRISMA_SHADOW_URL \
    bash "$SCRIPT" --name test_migration --user myuser \
    --shadow-database-url "postgresql://explicit@host/db" 2>&1)
rc=$?
assert_output_contains "uses CLI arg, not --user" "from --shadow-database-url argument" "$output"
assert_output_not_contains "does not fall back to --user" "constructed from --user" "$output"

# -----------------------------------------------------------
echo "=== Test 8: Env var takes priority over --user ==="
output=$(POSTGRES_PRISMA_SHADOW_URL="postgresql://env@host/db" \
    bash "$SCRIPT" --name test_migration --user myuser 2>&1)
rc=$?
assert_output_contains "uses env, not --user" "POSTGRES_PRISMA_SHADOW_URL env var" "$output"
assert_output_not_contains "does not fall back to --user" "constructed from --user" "$output"

# -----------------------------------------------------------
echo "=== Test 9: Password is masked in log output ==="
output=$(env -u POSTGRES_PRISMA_SHADOW_URL \
    bash "$SCRIPT" --name test_migration \
    --shadow-database-url "postgresql://admin:s3cret@db.example.com:5432/mydb" 2>&1)
rc=$?
assert_output_not_contains "password not in output" "s3cret" "$output"
assert_output_contains "masked URL shown" "***@" "$output"

# -----------------------------------------------------------
echo "=== Test 10: Unknown parameter ==="
output=$(bash "$SCRIPT" --name test_migration --bogus 2>&1)
rc=$?
assert_exit_code "exits with code 1" 1 "$rc"
assert_output_contains "reports unknown param" "Unknown parameter: --bogus" "$output"

# -----------------------------------------------------------
echo ""
echo "Results: $PASS passed, $FAIL failed"
if [ "$FAIL" -gt 0 ]; then
    exit 1
fi
