BEGIN;

CREATE OR REPLACE FUNCTION protect_archived_plan()
RETURNS TRIGGER AS $$
DECLARE
    semester_active BOOLEAN;
BEGIN
    LOCK TABLE semesters IN SHARE MODE;

    SELECT is_active
    INTO semester_active
    FROM semesters
    WHERE id = OLD.semester_id;

    IF semester_active IS DISTINCT FROM TRUE THEN
        RAISE EXCEPTION
            'لا يمكن تعديل أو حذف خطة مؤرشفة'
            USING ERRCODE = '23514';
    END IF;

    IF TG_OP = 'DELETE' THEN
        RETURN OLD;
    END IF;

    IF NEW.semester_id IS DISTINCT FROM OLD.semester_id THEN
        RAISE EXCEPTION
            'لا يمكن نقل الخطة إلى فصل دراسي آخر'
            USING ERRCODE = '23514';
    END IF;

    RETURN NEW;
END;
$$ LANGUAGE plpgsql;

DROP TRIGGER IF EXISTS trg_protect_archived_plan
ON plans;

CREATE TRIGGER trg_protect_archived_plan
BEFORE UPDATE OR DELETE ON plans
FOR EACH ROW
EXECUTE FUNCTION protect_archived_plan();

COMMIT;