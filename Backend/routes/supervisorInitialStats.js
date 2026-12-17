
const express = require("express");
const pool = require("../models/db");

const router = express.Router();

// =====================================================
// GET /supervisor-initial-stats
// =====================================================


router.get("/", async (req, res) => {
  try {
    const semesterId =
      req.query.semesterId === undefined
        ? null
        : Number(req.query.semesterId);

    // التحقق من رقم الفصل
    if (
      semesterId !== null &&
      (!Number.isInteger(semesterId) || semesterId <= 0)
    ) {
      return res.status(400).json({
        success: false,
        error: "رقم الفصل الدراسي غير صحيح",
      });
    }

    // ==========================================
    // جلب الرصيد الابتدائي من الفصل المؤرشف
    // ==========================================

    if (semesterId !== null) {
      const snapshot = await pool.query(
        `
        SELECT ss.initial_stats
        FROM semester_snapshots ss
        JOIN semesters s
          ON s.id = ss.semester_id
        WHERE ss.semester_id = $1
          AND s.is_active = FALSE
        `,
        [semesterId]
      );

      if (snapshot.rowCount > 0) {
        return res.json({
          success: true,
          data: snapshot.rows[0].initial_stats,
        });
      }
    }

    // ==========================================
    // جلب الرصيد الابتدائي من البيانات الحالية
    // ==========================================

    const result = await pool.query(
      `
      SELECT
        s.id AS supervisor_id,
        s.name AS supervisor_name,
        i.initial_count,
        i.note

      FROM supervisor_initial_stats i

      JOIN supervisors s
        ON s.id = i.supervisor_id

      WHERE i.semester_id = COALESCE(
        $1::INTEGER,
        (
          SELECT id
          FROM semesters
          WHERE is_active = TRUE
        )
      )

      ORDER BY s.id
      `,
      [semesterId]
    );

    return res.json({
      success: true,
      data: result.rows,
    });

  } catch (error) {
    console.error("Initial supervisor stats error:", error);

    return res.status(500).json({
      success: false,
      error: "تعذر تحميل الرصيد الابتدائي للمشرفين",
    });
  }
});


// =====================================================
// PUT /supervisor-initial-stats/:supervisorId
// =====================================================

router.put("/:supervisorId", async (req, res) => {
  let client;

  try {
    const supervisorId = Number(req.params.supervisorId);

    const rawCount =
      req.body?.initialCount ?? req.body?.initial_count;

    const initialCount = Number(rawCount);

    if (!Number.isInteger(supervisorId) || supervisorId <= 0) {
      return res.status(400).json({
        success: false,
        error: "معرف المشرف غير صحيح",
      });
    }

    if (
      rawCount === undefined ||
      rawCount === null ||
      rawCount === "" ||
      !Number.isInteger(initialCount) ||
      initialCount < 0
    ) {
      return res.status(400).json({
        success: false,
        error: "الرصيد الابتدائي يجب أن يكون عددًا صحيحًا غير سالب",
      });
    }

    client = await pool.connect();

    await client.query("BEGIN");

    await client.query(`
      LOCK TABLE semesters IN SHARE MODE
    `);

    const semesterResult = await client.query(`
      SELECT id
      FROM semesters
      WHERE is_active = TRUE
    `);

    if (!semesterResult.rows.length) {
      await client.query("ROLLBACK");

      return res.status(409).json({
        success: false,
        error: "لا يوجد فصل دراسي نشط",
      });
    }

    const semesterId = semesterResult.rows[0].id;

    if (
      req.body.semesterId !== undefined &&
      Number(req.body.semesterId) !== semesterId
    ) {
      await client.query("ROLLBACK");

      return res.status(409).json({
        success: false,
        error: "الفصل غير نشط أو تم تغييره",
      });
    }

    const supervisorCheck = await client.query(
      `SELECT id, name FROM supervisors WHERE id = $1`,
      [supervisorId]
    );

    if (!supervisorCheck.rowCount) {
      await client.query("ROLLBACK");

      return res.status(404).json({
        success: false,
        error: "المشرف غير موجود",
      });
    }

    const result = await client.query(
      `
      INSERT INTO supervisor_initial_stats (
        semester_id,
        supervisor_id,
        initial_count,
        updated_at
      )
      VALUES ($1, $2, $3, NOW())

      ON CONFLICT (semester_id, supervisor_id)

      DO UPDATE SET
        initial_count = EXCLUDED.initial_count,
        updated_at = NOW()

      RETURNING
        semester_id,
        supervisor_id,
        initial_count
      `,
      [semesterId, supervisorId, initialCount]
    );

    await client.query("COMMIT");

    return res.json({
      success: true,
      data: {
        ...result.rows[0],
        supervisor_name: supervisorCheck.rows[0].name,
      },
    });
  } catch (error) {
    if (client) await client.query("ROLLBACK");

    console.error("Error saving initial stat:", error);

    return res.status(500).json({
      success: false,
      error: error.message,
    });
  } finally {
    if (client) client.release();
  }
});

module.exports = router;
