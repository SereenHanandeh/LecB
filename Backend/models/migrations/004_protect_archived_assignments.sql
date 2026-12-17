BEGIN;

CREATE OR REPLACE FUNCTION assert_active_plan(
    target_plan_id UUID
)
RETURNS VOID AS $$
DECLARE
    semester_active BOOLEAN;
BEGIN
    LOCK TABLE semesters IN SHARE MODE;

    SELECT s.is_active
    INTO semester_active
    FROM plans p
    JOIN semesters s
        ON s.id = p.semester_id
    WHERE p.id = target_plan_id;

    IF semester_active IS DISTINCT FROM TRUE THEN
        RAISE EXCEPTION
            'لا يمكن تعديل بيانات خطة مؤرشفة أو غير موجودة'
            USING ERRCODE = '23514';
    END IF;
END;
$$ LANGUAGE plpgsql;


CREATE OR REPLACE FUNCTION protect_archived_plan_children()
RETURNS TRIGGER AS $$
BEGIN
    IF TG_OP IN ('UPDATE', 'DELETE') THEN
        PERFORM assert_active_plan(OLD.plan_id);
    END IF;

    IF TG_OP IN ('INSERT', 'UPDATE') THEN
        PERFORM assert_active_plan(NEW.plan_id);
    END IF;

    IF TG_OP = 'DELETE' THEN
        RETURN OLD;
    END IF;

    RETURN NEW;
END;
$$ LANGUAGE plpgsql;


DO $$
DECLARE
    table_name TEXT;
BEGIN
    FOREACH table_name IN ARRAY ARRAY[
    'assignments',
    'preassignments',
    'affinities',
    'assignment_locks',
    'room_assignments'
]
    LOOP
        EXECUTE format(
            'DROP TRIGGER IF EXISTS
             trg_protect_archived_children ON %I',
            table_name
        );

        EXECUTE format(
            'CREATE TRIGGER trg_protect_archived_children
             BEFORE INSERT OR UPDATE OR DELETE ON %I
             FOR EACH ROW
             EXECUTE FUNCTION
             protect_archived_plan_children()',
            table_name
        );
    END LOOP;
END;
$$;

COMMIT;