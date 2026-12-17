
const pool = require("../models/db");

// =====================================================
// Get supervisors
// =====================================================

async function list(req, res) {
  try {
    const activeOnly = req.query.active === "true";

    const semesterId =
      req.query.semesterId === undefined
        ? null
        : Number(req.query.semesterId);

    if (
      semesterId !== null &&
      (!Number.isInteger(semesterId) || semesterId <= 0)
    ) {
      return res.status(400).json({
        error: "رقم الفصل الدراسي غير صحيح.",
      });
    }

    if (semesterId !== null) {
      const snapshot = await pool.query(
        `
        SELECT ss.supervisors
        FROM semester_snapshots ss
        JOIN semesters s
          ON s.id = ss.semester_id
        WHERE ss.semester_id = $1
          AND s.is_active = FALSE
        `,
        [semesterId]
      );

      if (snapshot.rowCount > 0) {
        let supervisors = snapshot.rows[0].supervisors;

        if (activeOnly) {
          supervisors = supervisors.filter(
            (item) => item.active === true
          );
        }

        return res.json({
          message: "Archived supervisors fetched successfully",
          supervisors,
        });
      }
    }

    const result = await pool.query(
      activeOnly
        ? `SELECT * FROM supervisors
           WHERE active = TRUE ORDER BY id`
        : `SELECT * FROM supervisors ORDER BY id`
    );

    return res.json({
      message: "Supervisors fetched successfully",
      supervisors: result.rows,
    });

  } catch (err) {
    console.error(err);

    return res.status(500).json({
      error: "تعذر تحميل المشرفين.",
    });
  }
}


// =====================================================
// Create supervisor
// =====================================================

async function create(req, res) {
  try {
    const { name, active = true } = req.body;

    if (!name || !String(name).trim()) {
      return res.status(400).json({
        error: "اسم المشرف مطلوب.",
      });
    }

    if (typeof active !== "boolean") {
      return res.status(400).json({
        error: "حالة المشرف غير صحيحة.",
      });
    }

    const result = await pool.query(
      `INSERT INTO supervisors (name, active)
       VALUES ($1, $2)
       RETURNING *`,
      [String(name).trim(), active]
    );

    res.json({
      message: "Supervisor created successfully",
      supervisor: result.rows[0],
    });
  } catch (err) {
    console.error(err);

    res.status(500).json({
      error: "تعذر إضافة المشرف.",
    });
  }
}

// =====================================================
// Update supervisor
// =====================================================

async function update(req, res) {
  try {
    const { id } = req.params;
    const { name, active } = req.body;

    if (
      name !== undefined &&
      (typeof name !== "string" || !name.trim())
    ) {
      return res.status(400).json({
        error: "اسم المشرف غير صحيح.",
      });
    }

    if (
      active !== undefined &&
      typeof active !== "boolean"
    ) {
      return res.status(400).json({
        error: "حالة المشرف غير صحيحة.",
      });
    }

    const result = await pool.query(
      `UPDATE supervisors
       SET
         name = COALESCE($1, name),
         active = COALESCE($2, active)
       WHERE id = $3
       RETURNING *`,
      [
        name === undefined ? null : name.trim(),
        active ?? null,
        id,
      ]
    );

    if (result.rowCount === 0) {
      return res.status(404).json({
        error: "المشرف غير موجود.",
      });
    }

    res.json({
      message: "Supervisor updated successfully",
      supervisor: result.rows[0],
    });
  } catch (err) {
    console.error(err);

    res.status(500).json({
      error: "تعذر تعديل المشرف.",
    });
  }
}

// =====================================================
// Soft delete supervisor
// =====================================================

async function remove(req, res) {
  try {
    const { id } = req.params;

    const result = await pool.query(
      `UPDATE supervisors
       SET active = FALSE
       WHERE id = $1
       RETURNING *`,
      [id]
    );

    if (result.rowCount === 0) {
      return res.status(404).json({
        error: "المشرف غير موجود.",
      });
    }

    res.json({
      success: true,
      message: "تم إيقاف المشرف مع الاحتفاظ بتعييناته السابقة.",
      supervisor: result.rows[0],
    });
  } catch (err) {
    console.error(err);

    res.status(500).json({
      error: "تعذر إيقاف المشرف.",
    });
  }
}

module.exports = {
  list,
  create,
  update,
  remove,
};
