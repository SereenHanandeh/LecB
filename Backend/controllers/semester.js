const pool = require("../models/db");
const {
  createSemesterSnapshot,
} = require("../services/semesterSnapshot");

// جلب جميع الفصول الدراسية
async function getSemesters(req, res) {
  try {
    const { rows } = await pool.query(`
      SELECT
        s.*,
        (
          SELECT COUNT(*)::int
          FROM plans p
          WHERE p.semester_id = s.id
            AND p.deleted_at IS NULL
        ) AS plans_count
      FROM semesters s
      ORDER BY s.is_active DESC, s.created_at DESC
    `);

    return res.json({
      success: true,
      data: rows,
    });
  } catch (error) {
    return res.status(500).json({
      success: false,
      error: error.message,
    });
  }
}

// جلب الفصل الدراسي الحالي
async function getActiveSemester(req, res) {
  try {
    const { rows } = await pool.query(`
      SELECT *
      FROM semesters
      WHERE is_active = TRUE
    `);

    return res.json({
      success: true,
      data: rows[0] || null,
    });
  } catch (error) {
    return res.status(500).json({
      success: false,
      error: error.message,
    });
  }
}

// إنهاء الفصل الحالي وبدء فصل جديد

async function rolloverSemester(req, res) {
  const name = String(req.body.name ?? "").trim();
  const code = String(req.body.code ?? "").trim();

  const expectedSemesterId = Number(
    req.body.currentSemesterId
  );

  if (
    !name ||
    !code ||
    !Number.isInteger(expectedSemesterId) ||
    expectedSemesterId <= 0
  ) {
    return res.status(400).json({
      success: false,
      error: "اسم ورقم الفصل الجديد ومعرف الفصل الحالي مطلوبة",
    });
  }

  let client;

  try {
    client = await pool.connect();

    await client.query("BEGIN");

    await client.query(`
      LOCK TABLE semesters
      IN SHARE ROW EXCLUSIVE MODE
    `);

    const current = await client.query(`
      SELECT *
      FROM semesters
      WHERE is_active = TRUE
      FOR UPDATE
    `);

    if (
      !current.rows.length ||
      Number(current.rows[0].id) !== expectedSemesterId
    ) {
      await client.query("ROLLBACK");

      return res.status(409).json({
        success: false,
        error: "الفصل الحالي تغير، يرجى تحديث الصفحة",
      });
    }

    const activeSemester = current.rows[0];

    // التحقق من عدم تكرار رقم الفصل
    const existing = await client.query(
      `SELECT id FROM semesters WHERE code = $1`,
      [code]
    );

    if (existing.rows.length) {
      await client.query("ROLLBACK");

      return res.status(409).json({
        success: false,
        error: "رقم الفصل الدراسي مستخدم مسبقًا",
      });
    }

    // حفظ النسخة التاريخية قبل الأرشفة
    const snapshotResult = await createSemesterSnapshot(
      client,
      activeSemester.id
    );

    // أرشفة الفصل الحالي
    const archived = await client.query(
      `
      UPDATE semesters
      SET
        is_active = FALSE,
        archived_at = NOW()
      WHERE id = $1
      RETURNING *
      `,
      [activeSemester.id]
    );

    // إنشاء الفصل الجديد
    const created = await client.query(
      `
      INSERT INTO semesters (
        name,
        code,
        is_active
      )
      VALUES ($1, $2, TRUE)
      RETURNING *
      `,
      [name, code]
    );

    await client.query("COMMIT");

    return res.status(201).json({
      success: true,
      message: "تم أرشفة الفصل السابق وبدء فصل جديد",
      data: {
        archivedSemester: archived.rows[0],
        activeSemester: created.rows[0],
        snapshot: snapshotResult,
      },
    });

  } catch (error) {
    if (client) {
      await client.query("ROLLBACK").catch(console.error);
    }

    console.error("Semester rollover error:", error);

    return res.status(error.status || 500).json({
      success: false,
      error:
        error.status
          ? error.message
          : "حدث خطأ أثناء أرشفة الفصل الدراسي",
    });

  } finally {
    if (client) {
      client.release();
    }
  }
}


module.exports = {
  getSemesters,
  getActiveSemester,
  rolloverSemester,
};