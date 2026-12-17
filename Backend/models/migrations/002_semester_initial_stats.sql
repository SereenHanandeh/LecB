BEGIN;

ALTER TABLE supervisor_initial_stats
ADD COLUMN IF NOT EXISTS semester_id INTEGER
REFERENCES semesters(id) ON DELETE RESTRICT;

UPDATE supervisor_initial_stats
SET semester_id = (
    SELECT id
    FROM semesters
    WHERE code = '188410'
)
WHERE semester_id IS NULL;

ALTER TABLE supervisor_initial_stats
ALTER COLUMN semester_id SET NOT NULL;

-- إزالة قيود التفرد القديمة على supervisor_id فقط
DO $$
DECLARE
    constraint_record RECORD;
BEGIN
    FOR constraint_record IN
        SELECT conname
        FROM pg_constraint
        WHERE conrelid = 'supervisor_initial_stats'::regclass
          AND contype IN ('p', 'u')
          AND conkey = ARRAY[
              (
                  SELECT attnum
                  FROM pg_attribute
                  WHERE attrelid =
                      'supervisor_initial_stats'::regclass
                    AND attname = 'supervisor_id'
              )
          ]::smallint[]
    LOOP
        EXECUTE format(
            'ALTER TABLE supervisor_initial_stats DROP CONSTRAINT %I',
            constraint_record.conname
        );
    END LOOP;
END $$;

CREATE UNIQUE INDEX IF NOT EXISTS
idx_initial_stats_semester_supervisor
ON supervisor_initial_stats (
    semester_id,
    supervisor_id
);

COMMIT;