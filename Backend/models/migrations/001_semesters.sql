BEGIN;

CREATE TABLE IF NOT EXISTS semesters (
    id SERIAL PRIMARY KEY,
    name TEXT NOT NULL,
    code TEXT NOT NULL UNIQUE,
    is_active BOOLEAN NOT NULL DEFAULT FALSE,
    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
    archived_at TIMESTAMPTZ
);

CREATE UNIQUE INDEX IF NOT EXISTS idx_one_active_semester
ON semesters (is_active)
WHERE is_active = TRUE;

INSERT INTO semesters (name, code, is_active)
SELECT 'الفصل الأول', '188410', TRUE
WHERE NOT EXISTS (SELECT 1 FROM semesters)
ON CONFLICT (code) DO NOTHING;

ALTER TABLE plans
ADD COLUMN IF NOT EXISTS semester_id INTEGER
REFERENCES semesters(id) ON DELETE RESTRICT;

UPDATE plans
SET semester_id = (
    SELECT id FROM semesters WHERE code = '188410'
)
WHERE semester_id IS NULL;

ALTER TABLE plans
ALTER COLUMN semester_id SET NOT NULL;

CREATE INDEX IF NOT EXISTS idx_plans_semester
ON plans(semester_id);

COMMIT;