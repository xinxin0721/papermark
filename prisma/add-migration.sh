#!/bin/bash

# Default values
NAME=""
USER=""
SHADOW_DATABASE_URL=""

# Parse command line arguments
while [[ $# -gt 0 ]]; do
    case "$1" in
        --name)
            NAME="$2"
            shift 2
            ;;
        --user)
            USER="$2"
            shift 2
            ;;
        --shadow-database-url)
            SHADOW_DATABASE_URL="$2"
            shift 2
            ;;
        *)
            echo "Unknown parameter: $1"
            exit 1
            ;;
    esac
done

# Validate required parameters
if [ -z "$NAME" ]; then
    echo "Please provide a migration name"
    echo "Usage: ./add-migration.sh --name <migration_name> [--shadow-database-url <url> | --user <database_user>]"
    exit 1
fi

# Resolve shadow database URL with priority:
#   1. --shadow-database-url <url>  (explicit CLI argument)
#   2. POSTGRES_PRISMA_SHADOW_URL   (environment variable)
#   3. postgresql://<user>@localhost:5432/papermark-shadow-db  (legacy --user fallback)
SHADOW_URL_SOURCE=""
if [ -n "$SHADOW_DATABASE_URL" ]; then
    SHADOW_URL_SOURCE="cli"
elif [ -n "${POSTGRES_PRISMA_SHADOW_URL:-}" ]; then
    SHADOW_DATABASE_URL="$POSTGRES_PRISMA_SHADOW_URL"
    SHADOW_URL_SOURCE="env"
elif [ -n "$USER" ]; then
    SHADOW_DATABASE_URL="postgresql://${USER}@localhost:5432/papermark-shadow-db"
    SHADOW_URL_SOURCE="user-fallback"
else
    echo "Please provide a shadow database URL or database user"
    echo "Usage: ./add-migration.sh --name <migration_name> [--shadow-database-url <url> | --user <database_user>]"
    exit 1
fi

# Mask credentials in URL for safe logging: replace user:pass@ with ***@
mask_url() {
    echo "$1" | sed -E 's#://[^@]+@#://***@#'
}

echo "Using shadow database URL from: ${SHADOW_URL_SOURCE} ($(mask_url "$SHADOW_DATABASE_URL"))"

# Get current date in YYYYMMDD000000 format (midnight of current day)
date=$(date +%Y%m%d)000000

# Create migration name with date prefix
migration_name="${date}_${NAME}"

# Create migration directory
mkdir -p "prisma/migrations/${migration_name}" || {
    echo "Failed to create migration directory"
    exit 1
}

# Generate migration
npx prisma migrate diff \
    --from-migrations prisma/migrations \
    --to-schema-datasource prisma/schema \
    --shadow-database-url "$SHADOW_DATABASE_URL" \
    --script > "prisma/migrations/${migration_name}/migration.sql" || {
    echo "Failed to generate migration"
    exit 1
}

# Apply migration
npx prisma migrate resolve --applied "${migration_name}" || {
    echo "Failed to apply migration"
    exit 1
}

echo "Migration ${migration_name} created and applied successfully"



