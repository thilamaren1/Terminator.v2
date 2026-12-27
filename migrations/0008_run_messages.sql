-- Terminator v2 Migration 0008: persist chat conversation messages per run.
-- Idempotent and safe on both Supabase and vanilla Postgres.

CREATE TABLE IF NOT EXISTS run_messages (
    id          UUID PRIMARY KEY,
    run_id      UUID NOT NULL REFERENCES runs(id) ON DELETE CASCADE,
    role        TEXT NOT NULL CHECK (role IN ('user', 'assistant', 'error', 'system')),
    text        TEXT NOT NULL,
    created_at  TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_run_messages_run_id_created
    ON run_messages (run_id, created_at);

DO $$
BEGIN
    IF EXISTS (SELECT 1 FROM pg_roles WHERE rolname = 'service_role') THEN
        GRANT SELECT, INSERT, UPDATE, DELETE ON TABLE public.run_messages TO service_role;
    END IF;
END;
$$;
