BEGIN;

CREATE OR REPLACE FUNCTION protect_archived_duty_pool()
RETURNS TRIGGER AS $$
BEGIN
    IF TG_OP IN ('UPDATE', 'DELETE') THEN
        PERFORM assert_active_plan(
            OLD.plan_window_id
        );
    END IF;

    IF TG_OP IN ('INSERT', 'UPDATE') THEN
        PERFORM assert_active_plan(
            NEW.plan_window_id
        );
    END IF;

    IF TG_OP = 'DELETE' THEN
        RETURN OLD;
    END IF;

    RETURN NEW;
END;
$$ LANGUAGE plpgsql;

DROP TRIGGER IF EXISTS trg_protect_archived_duty_pool
ON duty_pool;

CREATE TRIGGER trg_protect_archived_duty_pool
BEFORE INSERT OR UPDATE OR DELETE
ON duty_pool
FOR EACH ROW
EXECUTE FUNCTION protect_archived_duty_pool();

COMMIT;