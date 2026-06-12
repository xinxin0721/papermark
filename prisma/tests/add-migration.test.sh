#!/bin/bash
# Tests for add-migration.sh
# Uses a mock npx to intercept prisma commands without actually running them.

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
SCRIPT_UNDER_TEST="${SCRIPT_DIR}/../add-migration.sh"

PASS=0
FAIL=0
TOTAL=0

# Colors (only when terminal supports it)
if [ -t 1 ]; then
    GREEN='\033[0;32m'
    RED='\033[0;31m'
    NC='\033[0m'
else
    GREEN=''
    RED=''
    NC=''
fi

# ---------- helpers ----------

setup_mock_env() {
    MOCK_DIR="$(mktemp -d)"
    # Create mock npx that records its arguments
    cat > "${MOCK_DIR}/npx" << 'MOCKEOF'
#!/bin/bash
# Record the full command line for later inspection
echo "$@" >> "${MOCK_NPX_LOG}"
# When called with "prisma migrate diff", produce fake SQL output
for arg in "$@"; do
    if [ "$arg" = "diff" ]; then
        echo "-- fake migration sql"
        exit 0
    fi
done
exit 0
MOCKEOF
    chmod +x "${MOCK_DIR}/npx"

    export MOCK_NPX_LOG="${MOCK_DIR}/npx.log"
    touch "$MOCK_NPX_LOG"

    # Work in a temp project dir so mkdir migrations doesn't pollute repo
    WORK_DIR="$(mktemp -d)"
    mkdir -p "${WORK_DIR}/prisma/migrations"
    cp "$SCRIPT_UNDER_TEST" "${WORK_DIR}/prisma/add-migration.sh"
    chmod +x "${WORK_DIR}/prisma/add-migration.sh"

    # Prepend mock dir to PATH so our npx wins
    ORIG_PATH="$PATH"
    export PATH="${MOCK_DIR}:${PATH}"
}

teardown_mock_env() {
    export PATH="$ORIG_PATH"
    rm -rf "$MOCK_DIR"
    rm -rf "$WORK_DIR"
    unset MOCK_NPX_LOG
}

run_script() {
    # Run from WORK_DIR so relative paths (prisma/migrations) resolve
    (cd "$WORK_DIR" && bash prisma/add-migration.sh "$@" 2>&1)
}

assert_eq() {
    local desc="$1" expected="$2" actual="$3"
    TOTAL=$((TOTAL + 1))
    if [ "$expected" = "$actual" ]; then
        echo -e "  ${GREEN}PASS${NC}: $desc"
        PASS=$((PASS + 1))
    else
        echo -e "  ${RED}FAIL${NC}: $desc"
        echo "    expected: $(echo "$expected" | head -5)"
        echo "    actual:   $(echo "$actual" | head -5)"
        FAIL=$((FAIL + 1))
    fi
}

assert_contains() {
    local desc="$1" needle="$2" haystack="$3"
    TOTAL=$((TOTAL + 1))
    if echo "$haystack" | grep -qF "$needle"; then
        echo -e "  ${GREEN}PASS${NC}: $desc"
        PASS=$((PASS + 1))
    else
        echo -e "  ${RED}FAIL${NC}: $desc"
        echo "    expected to contain: $needle"
        echo "    actual: $(echo "$haystack" | head -5)"
        FAIL=$((FAIL + 1))
    fi
}

assert_not_contains() {
    local desc="$1" needle="$2" haystack="$3"
    TOTAL=$((TOTAL + 1))
    if ! echo "$haystack" | grep -qF "$needle"; then
        echo -e "  ${GREEN}PASS${NC}: $desc"
        PASS=$((PASS + 1))
    else
        echo -e "  ${RED}FAIL${NC}: $desc"
        echo "    expected NOT to contain: $needle"
        echo "    actual: $(echo "$haystack" | head -5)"
        FAIL=$((FAIL + 1))
    fi
}

assert_exit_code() {
    local desc="$1" expected="$2" actual="$3"
    TOTAL=$((TOTAL + 1))
    if [ "$expected" = "$actual" ]; then
        echo -e "  ${GREEN}PASS${NC}: $desc"
        PASS=$((PASS + 1))
    else
        echo -e "  ${RED}FAIL${NC}: $desc"
        echo "    expected exit code: $expected"
        echo "    actual exit code:   $actual"
        FAIL=$((FAIL + 1))
    fi
}

# Capture the shadow-database-url value passed to npx from the mock log
extract_shadow_url() {
    local log="$1"
    # The log line looks like: prisma migrate diff --from-migrations ... --shadow-database-url <URL> --script
    sed -n 's/.*--shadow-database-url \([^ ]*\).*/\1/p' "$log" 2>/dev/null | head -1
}

# ---------- tests ----------

test_missing_name() {
    echo "TEST: missing --name shows error"
    setup_mock_env

    local output
    output="$(run_script --user testuser)" || true
    local code=$?
    # Re-run to capture exit code properly
    run_script --user testuser > /dev/null 2>&1 && code=0 || code=$?

    assert_exit_code "exit code is 1" "1" "$code"
    assert_contains "error mentions migration name" "Please provide a migration name" "$output"

    teardown_mock_env
}

test_missing_shadow_url_and_user() {
    echo "TEST: missing --shadow-database-url and --user shows error"
    setup_mock_env

    local output
    output="$(run_script --name test_migration)" || true
    local code
    run_script --name test_migration > /dev/null 2>&1 && code=0 || code=$?

    assert_exit_code "exit code is 1" "1" "$code"
    assert_contains "error mentions shadow database" "Please provide a shadow database URL or database user" "$output"

    teardown_mock_env
}

test_explicit_shadow_database_url() {
    echo "TEST: --shadow-database-url is used directly"
    setup_mock_env

    local shadow_url="postgresql://myuser:secret@remote.host:5432/shadow"
    local output
    output="$(run_script --name test_migration --shadow-database-url "$shadow_url")"
    local code=$?

    assert_exit_code "exit code is 0" "0" "$code"
    assert_contains "log shows cli source" "cli" "$output"

    # Verify the URL was actually passed to prisma
    local actual_url
    actual_url="$(extract_shadow_url "$MOCK_NPX_LOG")"
    assert_eq "shadow URL passed to prisma" "$shadow_url" "$actual_url"

    # Verify password is NOT in log output
    assert_not_contains "password not in log" "secret" "$output"
    assert_contains "masked URL in log" "***@" "$output"

    teardown_mock_env
}

test_explicit_url_no_user_required() {
    echo "TEST: --user is not required when --shadow-database-url is given"
    setup_mock_env

    local shadow_url="postgresql://admin:pass@db.example.com:5432/shadow_db"
    local output
    output="$(run_script --name my_migration --shadow-database-url "$shadow_url")"
    local code=$?

    assert_exit_code "exit code is 0" "0" "$code"
    assert_not_contains "no error about user" "Please provide" "$output"

    teardown_mock_env
}

test_env_var_shadow_url() {
    echo "TEST: POSTGRES_PRISMA_SHADOW_URL env var is used as fallback"
    setup_mock_env

    local env_url="postgresql://envuser:envpass@env.host:5432/env_shadow"
    export POSTGRES_PRISMA_SHADOW_URL="$env_url"

    local output
    output="$(run_script --name test_migration)"
    local code=$?

    assert_exit_code "exit code is 0" "0" "$code"
    assert_contains "log shows env source" "env" "$output"

    local actual_url
    actual_url="$(extract_shadow_url "$MOCK_NPX_LOG")"
    assert_eq "shadow URL from env passed to prisma" "$env_url" "$actual_url"

    # Password should not leak
    assert_not_contains "env password not in log" "envpass" "$output"

    unset POSTGRES_PRISMA_SHADOW_URL
    teardown_mock_env
}

test_cli_overrides_env() {
    echo "TEST: --shadow-database-url overrides POSTGRES_PRISMA_SHADOW_URL"
    setup_mock_env

    export POSTGRES_PRISMA_SHADOW_URL="postgresql://envuser:envpass@env.host:5432/env_shadow"
    local cli_url="postgresql://cliuser:clipass@cli.host:5432/cli_shadow"

    local output
    output="$(run_script --name test_migration --shadow-database-url "$cli_url")"
    local code=$?

    assert_exit_code "exit code is 0" "0" "$code"
    assert_contains "log shows cli source" "cli" "$output"

    local actual_url
    actual_url="$(extract_shadow_url "$MOCK_NPX_LOG")"
    assert_eq "cli URL wins over env" "$cli_url" "$actual_url"

    unset POSTGRES_PRISMA_SHADOW_URL
    teardown_mock_env
}

test_user_fallback() {
    echo "TEST: --user fallback constructs localhost URL"
    setup_mock_env

    # Make sure env var is unset
    unset POSTGRES_PRISMA_SHADOW_URL 2>/dev/null || true

    local output
    output="$(run_script --name test_migration --user mydbuser)"
    local code=$?

    assert_exit_code "exit code is 0" "0" "$code"
    assert_contains "log shows user-fallback source" "user-fallback" "$output"

    local actual_url
    actual_url="$(extract_shadow_url "$MOCK_NPX_LOG")"
    assert_eq "constructed URL from user" "postgresql://mydbuser@localhost:5432/papermark-shadow-db" "$actual_url"

    teardown_mock_env
}

test_user_fallback_no_password_leak() {
    echo "TEST: --user fallback log output is safe (no raw URL)"
    setup_mock_env

    unset POSTGRES_PRISMA_SHADOW_URL 2>/dev/null || true

    local output
    output="$(run_script --name test_migration --user mydbuser)"

    # The fallback URL has no password, but we still check masking works
    assert_contains "masked URL shown" "***@" "$output"

    teardown_mock_env
}

test_unknown_parameter() {
    echo "TEST: unknown parameter exits with error"
    setup_mock_env

    local output
    output="$(run_script --name test_migration --bogus)" || true
    local code
    run_script --name test_migration --bogus > /dev/null 2>&1 && code=0 || code=$?

    assert_exit_code "exit code is 1" "1" "$code"
    assert_contains "unknown param message" "Unknown parameter" "$output"

    teardown_mock_env
}

# ---------- run all ----------

echo "========================================="
echo "  add-migration.sh test suite"
echo "========================================="
echo ""

test_missing_name
echo ""
test_missing_shadow_url_and_user
echo ""
test_explicit_shadow_database_url
echo ""
test_explicit_url_no_user_required
echo ""
test_env_var_shadow_url
echo ""
test_cli_overrides_env
echo ""
test_user_fallback
echo ""
test_user_fallback_no_password_leak
echo ""
test_unknown_parameter
echo ""

echo "========================================="
echo "  Results: ${PASS}/${TOTAL} passed, ${FAIL} failed"
echo "========================================="

if [ "$FAIL" -gt 0 ]; then
    exit 1
fi
exit 0
