
BEGIN;

CREATE TABLE IF NOT EXISTS semester_snapshots (
    semester_id INTEGER PRIMARY KEY
        REFERENCES semesters(id) ON DELETE RESTRICT,

    supervisor_stats JSONB NOT NULL DEFAULT '[]'::jsonb,

    initial_stats JSONB NOT NULL DEFAULT '[]'::jsonb,

    assignments_report JSONB NOT NULL DEFAULT '[]'::jsonb,

    supervisors JSONB NOT NULL DEFAULT '[]'::jsonb,

    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);


CREATE TABLE IF NOT EXISTS plan_snapshots (
    plan_id UUID PRIMARY KEY
        REFERENCES plans(id) ON DELETE RESTRICT,

    semester_id INTEGER NOT NULL
        REFERENCES semesters(id) ON DELETE RESTRICT,

    payload JSONB NOT NULL,

    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);


CREATE INDEX IF NOT EXISTS idx_plan_snapshots_semester
ON plan_snapshots(semester_id);


CREATE OR REPLACE FUNCTION prevent_snapshot_changes()
RETURNS TRIGGER AS $$
BEGIN
    RAISE EXCEPTION
        'لا يمكن تعديل أو حذف النسخة التاريخية المؤرشفة'
        USING ERRCODE = '23514';
END;
$$ LANGUAGE plpgsql;


DROP TRIGGER IF EXISTS trg_protect_semester_snapshot
ON semester_snapshots;

CREATE TRIGGER trg_protect_semester_snapshot
BEFORE UPDATE OR DELETE ON semester_snapshots
FOR EACH ROW
EXECUTE FUNCTION prevent_snapshot_changes();


DROP TRIGGER IF EXISTS trg_protect_plan_snapshot
ON plan_snapshots;

CREATE TRIGGER trg_protect_plan_snapshot
BEFORE UPDATE OR DELETE ON plan_snapshots
FOR EACH ROW
EXECUTE FUNCTION prevent_snapshot_changes();

COMMIT;
