"""Mail scopes: a separate SMTP account for finance mail (pro-forma invoices),
with default CC addresses and a signature; mail_queue rows carry their scope
and a CC list.

Revision ID: jnpa80_finance_mail_scope
Revises: jnpa79_vcn_delay_remarks
Create Date: 2026-12-08
"""
from typing import Sequence, Union
from alembic import op

revision: str = 'jnpa80_finance_mail_scope'
down_revision: Union[str, None] = 'jnpa79_vcn_delay_remarks'
branch_labels: Union[str, Sequence[str], None] = None
depends_on: Union[str, Sequence[str], None] = None


def upgrade() -> None:
    op.execute("ALTER TABLE smtp_config ADD COLUMN IF NOT EXISTS scope TEXT NOT NULL DEFAULT 'general'")
    op.execute('ALTER TABLE smtp_config ADD COLUMN IF NOT EXISTS default_cc TEXT')
    op.execute('ALTER TABLE smtp_config ADD COLUMN IF NOT EXISTS signature TEXT')
    op.execute('CREATE UNIQUE INDEX IF NOT EXISTS uq_smtp_config_scope ON smtp_config(scope)')
    op.execute('ALTER TABLE mail_queue ADD COLUMN IF NOT EXISTS cc_email TEXT')
    op.execute("ALTER TABLE mail_queue ADD COLUMN IF NOT EXISTS scope TEXT NOT NULL DEFAULT 'general'")


def downgrade() -> None:
    op.execute('ALTER TABLE mail_queue DROP COLUMN IF EXISTS scope')
    op.execute('ALTER TABLE mail_queue DROP COLUMN IF EXISTS cc_email')
    op.execute('DROP INDEX IF EXISTS uq_smtp_config_scope')
    op.execute("DELETE FROM smtp_config WHERE scope <> 'general'")
    op.execute('ALTER TABLE smtp_config DROP COLUMN IF EXISTS signature')
    op.execute('ALTER TABLE smtp_config DROP COLUMN IF EXISTS default_cc')
    op.execute('ALTER TABLE smtp_config DROP COLUMN IF EXISTS scope')
