#!/bin/bash

# Default values
NAME=""
USER=""
SHADOW_DATABASE_URL=""

# Mask credentials in a URL for safe logging
# e.g. postgresql://user:pass@host:5432/db -> postgresql://***@host:5432/db
mask_url() {
    echo "$1" | sed -E 's|://[^@]*@|://***@|'
}

# Parse command line arguments
while [[ $# -gt 0 ]]; do
    case $1 in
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

# Resolve shadow database URL: CLI arg > env var > --user fallback
if [ -n "$SHADOW_DATABASE_URL" ]; then
    echo "Using shadow database URL from --shadow-database-url argument"
elif [ -n "$POSTGRES_PRISMA_SHADOW_URL" ]; then
    SHADOW_DATABASE_URL="$POSTGRES_PRISMA_SHADOW_URL"
    echo "Using shadow database URL from POSTGRES_PRISMA_SHADOW_URL env var"
elif [ -n "$USER" ]; then
    SHADOW_DATABASE_URL="postgresql://${USER}@localhost:5432/papermark-shadow-db"
    echo "Using shadow database URL constructed from --user"
fi

# Validate required parameters
if [ -z "$NAME" ]; then
    echo "Error: Please provide a migration name"
    echo "Usage: ./add-migration.sh --name <migration_name> [--shadow-database-url <url>] [--user <database_user>]"
    exit 1
fi

if [ -z "$SHADOW_DATABASE_URL" ]; then
    echo "Error: No shadow database URL provided"
    echo "Provide one of: --shadow-database-url <url>, POSTGRES_PRISMA_SHADOW_URL env var, or --user <database_user>"
    exit 1
fi

# Get current date in YYYYMMDD000000 format (midnight of current day)
date=$(date +%Y%m%d)000000

# Create migration name with date prefix
migration_name="${date}_${NAME}"

echo "Creating migration: ${migration_name}"
echo "Shadow database: $(mask_url "$SHADOW_DATABASE_URL")"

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
