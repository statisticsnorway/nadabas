# Access workbook migration compatibility

When an older database is opened, NADABAS assigns missing workbook identities
before loading related domain collections. Existing identities are preserved.
Exchange databases skip this migration.

Some older Access databases failed when an update looked up a workbook name
using its existing index. The Access backfill compares the legacy name with
an empty string appended. The subsequent index rebuild and ID generation are
unchanged. SQL Server keeps its existing predicate.

A failed migration-history read or a failed schema change stops the upgrade.
The error identifies the schema step. An incomplete upgrade does not write
the completion marker. Keep a backup before upgrading. Check the database
state before retrying, as earlier schema changes may have taken effect.
