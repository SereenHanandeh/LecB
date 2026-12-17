const {
  createPlanRow,
  saveDutyPool,
  savePreassignments,
  saveAffinities,
  fetchPlan,
  lockRow,
  unlockRow,
  moveAssignmentSvc,
  planStats,
  getAllPlans,
  updatePlanStatusRow,
  getAcceptedSupervisorStatsSvc,
  deletePlanSvc,
  saveRoomAssignments,
  deleteAssignmentsSvc,
  moveAssignmentsToPlanSvc,
  updateSessionGroupSvc,
  getDeletedPlansSvc, 
  restorePlanSvc
} = require("../services/plan.js");

const { generatePlan } = require("../services/excel.js");
const pool = require("../models/db");

const planService = require("../services/plan.js");

console.log("====================================");
console.log("🔍 PLAN SERVICE DEBUG");
console.log("📁 Loaded plan.js exports:");
console.log(Object.keys(planService));
console.log("🔧 createPlanRow type:", typeof planService.createPlanRow);
console.log("====================================");

console.log(
  "🔍 plan service exports:",
  Object.keys(require("../services/plan.js")),
);

// =====================================================
// Error Handler
// =====================================================

function handleError(res, err, message = "Internal server error") {
  console.error(`❌ ${message}:`, err);

 return res.status(err.status || 500).json({
  success: false,
  error: err.message || message,
});
}

function getSemesterId(req) {
  const value = req.query.semesterId;

  if (value === undefined) {
    return null;
  }

  const id = Number(value);

  if (!Number.isInteger(id) || id <= 0) {
    const error = new Error("معرف الفصل غير صالح");
    error.status = 400;
    throw error;
  }

  return id;
}

// Create Plan
async function createPlan(req, res) {
  try {
    const {
      name,
      excelBatchId: excelBatchIdCamel,
      excel_batch_id,
      dateFrom: dateFromCamel,
      date_from,
      dateTo: dateToCamel,
      date_to,
      category,
      planCategory,
      plan_category,
      roomConfig,
    } = req.body;

    const excelBatchId = excelBatchIdCamel ?? excel_batch_id;
    const dateFrom = dateFromCamel ?? date_from;
    const dateTo = dateToCamel ?? date_to;

    const selectedCategory = category ?? planCategory ?? plan_category;

    // ==============================
    // Required fields
    // ==============================
if (!excelBatchId || !dateFrom || !dateTo) {
  return res.status(400).json({
    success: false,
    error: "excelBatchId, dateFrom and dateTo are required",
  });
}

    // ==============================
    // Validate category
    // ==============================

    const allowedCategories = ["مدمج", "دبلوم", "متطلبات"];

    if (!allowedCategories.includes(selectedCategory)) {
      return res.status(400).json({
        success: false,
        error: "يجب اختيار فئة صحيحة للخطة: مدمج، دبلوم، أو متطلبات",
      });
    }

    // ==============================
    // Validate dates
    // ==============================

    const fromDate = new Date(dateFrom);
    const toDate = new Date(dateTo);

    if (Number.isNaN(fromDate.getTime()) || Number.isNaN(toDate.getTime())) {
      return res.status(400).json({
        success: false,
        error: "Invalid dateFrom or dateTo",
      });
    }

    if (fromDate > toDate) {
      return res.status(400).json({
        success: false,
        error: "dateFrom cannot be after dateTo",
      });
    }

    const safeRoomConfig =
      roomConfig && typeof roomConfig === "object"
        ? {
            groupBySupervisor: Boolean(roomConfig.groupBySupervisor),
            pool: Array.isArray(roomConfig.pool)
              ? [...new Set(roomConfig.pool.map(String))]
              : [],
          }
        : null;

    // ==============================
    // Create plan
    // ==============================

    const plan = await createPlanRow({
      name,
      excelBatchId,
      dateFrom,
      dateTo,
      category: selectedCategory,
      roomConfig: safeRoomConfig,
    });

    console.log("========================================");
    console.log("✅ CREATED PLAN");
    console.log("🆔 Plan:", plan);
    console.log("📂 Category:", selectedCategory);
    console.log("========================================");

    return res.status(201).json({
      success: true,
      message: "Plan created successfully",
      data: plan,
    });
  } catch (err) {
    return handleError(res, err, "Error creating plan");
  }
}

// =====================================================
// Set Duty Pool
// =====================================================

async function setDutyPool(req, res) {
  try {
    const { planId } = req.params;
    const { supervisorIds } = req.body;

    console.log("========================================");
    console.log("🎯 SET DUTY POOL");
    console.log("📌 planId:", planId);
    console.log("📌 supervisorIds received:", supervisorIds);
    console.log(
      "📌 supervisorIds type:",
      Array.isArray(supervisorIds) ? "array" : typeof supervisorIds,
    );
    console.log("========================================");

    // planId هو UUID
    if (!planId) {
      return res.status(400).json({
        success: false,
        error: "planId is required",
      });
    }

    if (!Array.isArray(supervisorIds)) {
      return res.status(400).json({
        success: false,
        error: "supervisorIds must be an array",
      });
    }

   
    const uniqueIds = Array.from(
      new Set(
        supervisorIds
          .map((item) => {
            // إذا كان ID مباشر
            if (typeof item === "number" || typeof item === "string") {
              return Number(item);
            }

            // إذا كان Object
            if (item && typeof item === "object") {
              return Number(item.id ?? item.supervisorId ?? item.supervisor_id);
            }

            return NaN;
          })
          .filter((id) => Number.isInteger(id)),
      ),
    );

      console.log("📌 normalized supervisor IDs:", uniqueIds);

    if (!uniqueIds.length) {
      return res.status(400).json({
        success: false,
        error: "At least one valid supervisor is required",
      });
    }

    // الإبقاء على المشرفين النشطين فقط
    const activeResult = await pool.query(
      "SELECT id FROM supervisors WHERE id = ANY($1::int[]) AND active = true",
      [uniqueIds],
    );

    const activeIds = activeResult.rows.map((row) => Number(row.id));
    const skippedIds = uniqueIds.filter((id) => !activeIds.includes(id));

    if (!activeIds.length) {
      return res.status(400).json({
        success: false,
        error: "لا يوجد مشرفون نشطون ضمن الاختيار. فعّلي المشرفين أولًا.",
      });
    }

    await saveDutyPool(planId, activeIds);

    console.log("✅ Duty pool saved successfully", { activeIds, skippedIds });

    return res.json({
      success: true,
      message: "Duty pool saved successfully",
      data: {
        supervisorIds: activeIds,
        skippedInactive: skippedIds,
      },
    });
  } catch (err) {
    return handleError(res, err, "Error setting duty pool");
  }
}

// =====================================================
// Add Preassignments
// =====================================================

async function addPreassignments(req, res) {
  try {
    const { planId } = req.params;
    const items = req.body;

    // planId هو UUID
    if (!planId) {
      return res.status(400).json({
        success: false,
        error: "planId is required",
      });
    }

    if (!Array.isArray(items)) {
      return res.status(400).json({
        success: false,
        error: "Body must be an array",
      });
    }

    await savePreassignments(planId, items);

    return res.json({
      success: true,
      message: "Preassignments saved successfully",
      data: null,
    });
  } catch (err) {
    return handleError(res, err, "Error saving preassignments");
  }
}

// =====================================================
// Add Affinities
// =====================================================

async function addAffinities(req, res) {
  try {
    const { planId } = req.params;
    const items = req.body;

    // planId هو UUID
    if (!planId) {
      return res.status(400).json({
        success: false,
        error: "planId is required",
      });
    }

    if (!Array.isArray(items)) {
      return res.status(400).json({
        success: false,
        error: "Body must be an array",
      });
    }

    const saved = await saveAffinities(planId, items);

    return res.json({
      success: true,
      message: "Affinities saved successfully",
      data: saved,
    });
  } catch (err) {
    return handleError(res, err, "Error saving affinities");
  }
}

// =====================================================
// Generate Plan
// =====================================================

async function generate(req, res) {
  try {
    const { planId } = req.params;

    const {
      variant = 1,
      minimumPeriodsEnabled = false,
      minimumPeriods = 4,
      twoProfessorsPerSupervisorEnabled = false,
    } = req.body || {};

    if (!planId) {
      return res.status(400).json({
        success: false,
        error: "planId is required",
      });
    }

    const parsedVariant = Number(variant);

    if (!Number.isInteger(parsedVariant) || parsedVariant < 1) {
      return res.status(400).json({
        success: false,
        error: "variant must be a positive integer",
      });
    }

    const parsedMinimumEnabled = Boolean(minimumPeriodsEnabled);

    const parsedMinimumPeriods = Number(minimumPeriods);

    if (!Number.isInteger(parsedMinimumPeriods) || parsedMinimumPeriods < 1) {
      return res.status(400).json({
        success: false,
        error: "minimumPeriods must be a positive integer",
      });
    }

    console.log("🚀 GENERATING PLAN", {
      planId,
      variant: parsedVariant,
      minimumPeriodsEnabled: parsedMinimumEnabled,
      minimumPeriods: parsedMinimumPeriods,
    });

    const generated = await generatePlan(
      planId,
      parsedVariant,
      parsedMinimumEnabled,
      parsedMinimumPeriods,
      twoProfessorsPerSupervisorEnabled,
    );

    console.log("✅ Generated plan:", generated);

    return res.json({
      success: true,

      message: "Plan generated successfully",

      data: generated,

      stats: generated.statistics || null,

      downloadUrl: `/exports/plan_${planId}.xlsx`,
    });
  } catch (err) {
    return handleError(res, err, "Error generating plan");
  }
}

// =====================================================
// Get One Plan
// =====================================================

async function getPlan(req, res) {
  try {
    const { planId } = req.params;

    // planId هو UUID
    if (!planId) {
      return res.status(400).json({
        success: false,
        error: "planId is required",
      });
    }

    console.log("🔎 Fetching plan:", planId);

    const plan = await fetchPlan(planId);

    if (!plan) {
      return res.status(404).json({
        success: false,
        error: "Plan not found",
      });
    }

    return res.json({
      success: true,
      message: "Plan fetched successfully",
      data: plan,
    });
  } catch (err) {
    return handleError(res, err, "Error fetching plan");
  }
}

// =====================================================
// Get All Plans
// =====================================================

async function getPlans(req, res) {
  try {
    const semesterId = getSemesterId(req);

    const plans = await getAllPlans(semesterId);

    return res.json({
      success: true,
      message: "Plans fetched successfully",
      data: plans,
    });
  } catch (err) {
    return handleError(
      res,
      err,
      "Error fetching plans"
    );
  }
}

// =====================================================
// Lock Assignment
// =====================================================

async function lockAssignment(req, res) {
  try {
    const { planId } = req.params;

    const { sessionGroupId, supervisorId } = req.body;

    // planId هو UUID
    if (!planId || sessionGroupId == null || supervisorId == null) {
      return res.status(400).json({
        success: false,
        error: "planId, sessionGroupId and supervisorId are required",
      });
    }

    const parsedSessionGroupId = Number(sessionGroupId);

    const parsedSupervisorId = Number(supervisorId);

    if (
      !Number.isInteger(parsedSessionGroupId) ||
      !Number.isInteger(parsedSupervisorId)
    ) {
      return res.status(400).json({
        success: false,
        error: "sessionGroupId and supervisorId must be valid integers",
      });
    }

    await lockRow(planId, parsedSessionGroupId, parsedSupervisorId);

    return res.json({
      success: true,
      message: "Assignment locked successfully",
      data: null,
    });
  } catch (err) {
    return handleError(res, err, "Error locking assignment");
  }
}

// =====================================================
// Unlock Assignment
// =====================================================

async function unlockAssignment(req, res) {
  try {
    const { planId, sessionGroupId } = req.params;

    // planId هو UUID
    if (!planId || !sessionGroupId) {
      return res.status(400).json({
        success: false,
        error: "planId and sessionGroupId are required",
      });
    }

    const parsedSessionGroupId = Number(sessionGroupId);

    if (!Number.isInteger(parsedSessionGroupId)) {
      return res.status(400).json({
        success: false,
        error: "sessionGroupId must be a valid integer",
      });
    }

    await unlockRow(planId, parsedSessionGroupId);

    return res.json({
      success: true,
      message: "Assignment unlocked successfully",
      data: null,
    });
  } catch (err) {
    return handleError(res, err, "Error unlocking assignment");
  }
}

// =====================================================
// Move Assignment
// =====================================================

async function moveAssignment(req, res) {
  try {
    const { planId } = req.params;

    const { fromSupervisorId, toSupervisorId, sessionGroupId ,force } = req.body;

    console.log("====================================");
    console.log("🔄 MOVE ASSIGNMENT REQUEST");
    console.log("📌 planId:", planId);
    console.log("📌 req.body:", req.body);
    console.log("📌 fromSupervisorId:", fromSupervisorId);
    console.log("📌 toSupervisorId:", toSupervisorId);
    console.log("📌 sessionGroupId:", sessionGroupId);
    console.log("====================================");

    // التأكد من وجود القيم
    if (
      !planId ||
      fromSupervisorId == null ||
      toSupervisorId == null ||
      sessionGroupId == null
    ) {
      console.log("❌ Missing required values");

      return res.status(400).json({
        success: false,
        error:
          "planId, fromSupervisorId, toSupervisorId and sessionGroupId are required",
      });
    }

    const parsedFromSupervisorId = Number(fromSupervisorId);
    const parsedToSupervisorId = Number(toSupervisorId);
    const parsedSessionGroupId = Number(sessionGroupId);

    console.log("🔢 Parsed values:");
    console.log("from:", parsedFromSupervisorId);
    console.log("to:", parsedToSupervisorId);
    console.log("sessionGroup:", parsedSessionGroupId);

    // التأكد أن القيم أرقام صحيحة
    if (
      !Number.isInteger(parsedFromSupervisorId) ||
      !Number.isInteger(parsedToSupervisorId) ||
      !Number.isInteger(parsedSessionGroupId)
    ) {
      console.log("❌ Invalid integer values");

      return res.status(400).json({
        success: false,
        error: "Supervisor IDs and sessionGroupId must be valid integers",
      });
    }

    console.log("✅ Controller validation passed");

   await moveAssignmentSvc(planId, {
  fromSupervisorId: parsedFromSupervisorId,
  toSupervisorId: parsedToSupervisorId,
  sessionGroupId: parsedSessionGroupId,
  force: force === true,
});

    console.log("✅ Assignment moved successfully");

    return res.json({
      success: true,
      message: "Assignment moved successfully",
      data: null,
    });
  } catch (err) {
    console.error("❌ MOVE ASSIGNMENT ERROR");
    console.error(err);
    console.error("Message:", err.message);
    console.error("Stack:", err.stack);

    return handleError(res, err, "Error moving assignment");
  }
}

async function setRoomAssignments(req, res) {
  try {
    const { planId } = req.params;
    const { rooms } = req.body;

    const saved = await saveRoomAssignments(planId, rooms || []);

    return res.json({ success: true, data: saved });
  } catch (err) {
    console.error("❌ Error saving room assignments:", err);
    return res.status(500).json({
      success: false,
      message: err.message || "Failed to save room assignments",
    });
  }
}

// =====================================================
// Get Stats
// =====================================================

async function getStats(req, res) {
  try {
    const { planId } = req.params;

    // planId هو UUID
    if (!planId) {
      return res.status(400).json({
        success: false,
        error: "planId is required",
      });
    }

    const stats = await planStats(planId);

    return res.json({
      success: true,
      message: "Plan stats fetched successfully",
      data: stats,
    });
  } catch (err) {
    return handleError(res, err, "Error fetching stats");
  }
}

// =====================================================
// Update Plan Status (Accept / Reject)
// =====================================================

async function updateStatus(req, res) {
  try {
    const { planId } = req.params;
    const { status } = req.body;

    // planId هو UUID
    if (!planId) {
      return res.status(400).json({
        success: false,
        error: "planId is required",
      });
    }

    const allowedStatuses = ["draft", "accepted", "rejected"];

    if (!allowedStatuses.includes(status)) {
      return res.status(400).json({
        success: false,
        error: "status must be one of: draft, accepted, rejected",
      });
    }

    console.log("========================================");
    console.log("📌 UPDATE PLAN STATUS");
    console.log("📌 planId:", planId);
    console.log("📌 status:", status);
    console.log("========================================");

    const updated = await updatePlanStatusRow(planId, status);

    if (!updated) {
      return res.status(404).json({
        success: false,
        error: "Plan not found",
      });
    }

    console.log("✅ Plan status updated successfully:", updated);

    return res.json({
      success: true,
      message: "Plan status updated successfully",
      data: updated,
    });
  } catch (err) {
    return handleError(res, err, "Error updating plan status");
  }
}

// =====================================================
// Delete Plan
// =====================================================

async function deletePlan(req, res) {
  const { planId } = req.params;

  console.log("🗑️ DELETE PLAN");
  console.log("📌 planId:", planId);
  console.log("📌 type:", typeof planId);

  if (!planId) {
    return res.status(400).json({
      success: false,
      error: "معرف الخطة مطلوب.",
    });
  }

  try {
    const deletedPlan = await deletePlanSvc(planId);

    return res.json({
      success: true,
      message: "تم حذف الخطة بنجاح.",
      data: deletedPlan,
    });
  } catch (error) {
    console.error("❌ DELETE PLAN ERROR:", error);

    if (error.status === 404) {
      return res.status(404).json({
        success: false,
        error: error.message,
      });
    }

    return res.status(500).json({
      success: false,
      error: "تعذر حذف الخطة.",
      debug: error.message,
    });
  }
}

// =====================================================
// Accepted Plans Supervisor Statistics
// =====================================================

async function getAcceptedSupervisorStats(req, res) {
  try {
    const semesterId = getSemesterId(req);

    const stats =
      await getAcceptedSupervisorStatsSvc(
        semesterId
      );

    return res.json({
      success: true,
      data: stats,
    });
  } catch (err) {
    return handleError(
      res,
      err,
      "Error fetching supervisor statistics"
    );
  }
}


// =====================================================
// Delete Assignments (Bulk)
// =====================================================

async function deleteAssignments(req, res) {
  try {
    const { planId } = req.params;
    const { sessionGroupIds } = req.body;

    if (!planId) {
      return res.status(400).json({ success: false, error: "planId is required" });
    }

    if (!Array.isArray(sessionGroupIds) || !sessionGroupIds.length) {
      return res.status(400).json({
        success: false,
        error: "sessionGroupIds must be a non-empty array",
      });
    }

    const result = await deleteAssignmentsSvc(planId, sessionGroupIds);

    return res.json({
      success: true,
      message: "Assignments deleted successfully",
      data: result,
    });
  } catch (err) {
    return handleError(res, err, "Error deleting assignments");
  }
}

// =====================================================
// Move Assignments To Another Plan (Bulk)
// =====================================================

async function moveAssignmentsToPlan(req, res) {
  try {
    const { planId } = req.params;
    const { sessionGroupIds, targetPlanId } = req.body;

    if (!planId) {
      return res.status(400).json({ success: false, error: "planId is required" });
    }

    if (!Array.isArray(sessionGroupIds) || !sessionGroupIds.length) {
      return res.status(400).json({
        success: false,
        error: "sessionGroupIds must be a non-empty array",
      });
    }

    if (!targetPlanId) {
      return res.status(400).json({
        success: false,
        error: "targetPlanId is required",
      });
    }

    const result = await moveAssignmentsToPlanSvc(
      planId,
      targetPlanId,
      sessionGroupIds,
    );

    return res.json({
      success: true,
      message: "Assignments moved successfully",
      data: result,
    });
  } catch (err) {
    if (err.status === 400 || err.status === 404) {
      return res.status(err.status).json({ success: false, error: err.message });
    }

    return handleError(res, err, "Error moving assignments");
  }
}



// =====================================================
// Update Session Group Fields
// =====================================================

async function updateSessionGroup(req, res) {
  try {
    const { planId, sessionGroupId } = req.params;

    const parsedSessionGroupId = Number(sessionGroupId);

    if (!planId || !Number.isInteger(parsedSessionGroupId)) {
      return res.status(400).json({
        success: false,
        error: "planId and a valid sessionGroupId are required",
      });
    }

    const allowed = [
      "crn",
      "course_name",
      "professor_name",
      "phone",
      "date",
      "period_label",
      "time_from",
      "time_to",
    ];

    const fields = {};

    allowed.forEach((key) => {
      if (req.body && req.body[key] !== undefined) {
        fields[key] = String(req.body[key]).trim();
      }
    });

    if (!Object.keys(fields).length) {
      return res.status(400).json({
        success: false,
        error: "No valid fields to update",
      });
    }

    // التحقق من الحقول الإلزامية
    for (const key of ["crn", "date", "period_label"]) {
      if (key in fields && !fields[key]) {
        return res.status(400).json({
          success: false,
          error: `${key} cannot be empty`,
        });
      }
    }

    if ("date" in fields && Number.isNaN(new Date(fields.date).getTime())) {
      return res.status(400).json({
        success: false,
        error: "Invalid date",
      });
    }

    const updated = await updateSessionGroupSvc(
      planId,
      parsedSessionGroupId,
      fields,
    );

    return res.json({
      success: true,
      message: "Session group updated successfully",
      data: updated,
    });
  } catch (err) {
    if (err.status === 400 || err.status === 404) {
      return res.status(err.status).json({ success: false, error: err.message });
    }

    return handleError(res, err, "Error updating session group");
  }
}

async function getAssignmentsReport(req, res) {
  try {
    const semesterId = getSemesterId(req);

    if (semesterId !== null) {
  const snapshot = await pool.query(
    `
    SELECT ss.assignments_report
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
      data: snapshot.rows[0].assignments_report,
    });
  }
}

    const { rows } = await pool.query(
      `
      SELECT
        a.plan_id,
        p.status AS plan_status,
        p.category AS category,
        p.semester_id,

        to_char(
          sg.date,
          'YYYY-MM-DD'
        ) AS date,

        sg.period_label,
        sg.time_from,
        sg.time_to,

        s.id AS supervisor_id,
        s.name AS supervisor_name

      FROM assignments a

      JOIN plans p
        ON p.id = a.plan_id

      JOIN session_groups sg
        ON sg.id = a.session_group_id

      JOIN supervisors s
        ON s.id = a.supervisor_id

      WHERE p.status = 'accepted'
        AND p.deleted_at IS NULL

        AND p.semester_id = COALESCE(
          $1::int,
          (
            SELECT id
            FROM semesters
            WHERE is_active = TRUE
          )
        )

      ORDER BY
        sg.date,
        sg.time_from,
        sg.period_label,
        s.name
      `,
      [semesterId]
    );

    return res.json({
      success: true,
      data: rows,
    });
  } catch (err) {
    return handleError(
      res,
      err,
      "Error fetching assignments report"
    );
  }
}

async function getDeletedPlans(req, res) {
  try {
    const semesterId = getSemesterId(req);

    const plans = await getDeletedPlansSvc(
      semesterId
    );

    return res.json({
      success: true,
      data: plans,
    });
  } catch (err) {
    return handleError(
      res,
      err,
      "Error fetching deleted plans"
    );
  }
}

async function restorePlan(req, res) {
  try {
    const { planId } = req.params;

    if (!planId) {
      return res.status(400).json({ success: false, error: "معرف الخطة مطلوب." });
    }

    const restored = await restorePlanSvc(planId);

    return res.json({
      success: true,
      message: "تم استرجاع الخطة بنجاح.",
      data: restored,
    });
  } catch (err) {
    if (err.status === 404) {
      return res.status(404).json({ success: false, error: err.message });
    }
    return handleError(res, err, "Error restoring plan");
  }
}


// =====================================================
// Exports
// =====================================================

module.exports = {
  createPlan,
  setDutyPool,
  addPreassignments,
  addAffinities,
  generate,
  getPlan,
  getPlans,
  lockAssignment,
  unlockAssignment,
  moveAssignment,
  setRoomAssignments,
  getStats,
  updateStatus,
  deletePlan,
  getAcceptedSupervisorStats,
  deleteAssignments,
  moveAssignmentsToPlan,
  updateSessionGroup,
  getAssignmentsReport,
  getDeletedPlans,
  restorePlan
};
