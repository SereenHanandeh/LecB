const pool = require("../models/db");

const { getActiveRoomNumbers } = require("./room.js");

function formatPlanDate(value) {
  const m = String(value ?? "").match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[3]}/${m[2]}/${m[1]}`;

  const d = new Date(value);
  if (Number.isNaN(d.getTime())) return String(value);

  return `${String(d.getDate()).padStart(2, "0")}/${String(
    d.getMonth() + 1,
  ).padStart(2, "0")}/${d.getFullYear()}`;
}

// "20/11/2026 دبلوم" ثم "20/11/2026 دبلوم 2" ثم "... 3"
async function buildUniquePlanName(dateFrom,
  dateTo,
  category,
  semesterId,
  db = pool) {
  const from = formatPlanDate(dateFrom);
  const to = formatPlanDate(dateTo);

  const dateLabel = from === to ? from : `${from} - ${to}`;
  const base = `${dateLabel} ${category}`;

  // نعدّ كل الخطط بما فيها المحذوفة، حتى لا يتكرر الاسم عند الاسترجاع
const { rows } = await db.query(
  `
  SELECT name
  FROM plans
  WHERE name LIKE $1
    AND semester_id = $2
  `,
  [`${base}%`, semesterId]
);

  const escaped = base.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const re = new RegExp(`^${escaped}(?: (\\d+))?$`);

  let max = 0;

  rows.forEach((r) => {
    const m = re.exec(r.name || "");
    if (m) max = Math.max(max, m[1] ? Number(m[1]) : 1);
  });

  return max === 0 ? base : `${base} ${max + 1}`;
}
// =====================================================
// إنشاء خطة جديدة
// =====================================================

async function createPlanRow({
  name,
  excelBatchId,
  dateFrom,
  dateTo,
  category,
  roomConfig = null,
}) {
  const client = await pool.connect();

  try {
    await client.query("BEGIN");

    await client.query(`
      LOCK TABLE semesters
      IN SHARE MODE
    `);

    const semesterResult = await client.query(`
      SELECT id
      FROM semesters
      WHERE is_active = TRUE
    `);

    if (!semesterResult.rows.length) {
      throw new Error("لا يوجد فصل دراسي نشط");
    }

    const semesterId = semesterResult.rows[0].id;

    const finalName = await buildUniquePlanName(
      dateFrom,
      dateTo,
      category,
      semesterId,
      client,
    );

    const result = await client.query(
      `
      INSERT INTO plans (
        name,
        excel_batch_id,
        date_from,
        date_to,
        category,
        room_config,
        semester_id
      )
      VALUES (
        $1, $2, $3, $4, $5, $6::jsonb, $7
      )
      RETURNING *
      `,
      [
        finalName,
        excelBatchId,
        dateFrom,
        dateTo,
        category,
        roomConfig ? JSON.stringify(roomConfig) : null,
        semesterId,
      ],
    );

    await client.query("COMMIT");

    return result.rows[0];
  } catch (error) {
    await client.query("ROLLBACK");
    throw error;
  } finally {
    client.release();
  }
}

// =====================================================
// Duty Pool
// =====================================================

async function saveDutyPool(planId, supervisorIds = []) {
  await pool.query(
    `
    DELETE FROM duty_pool
    WHERE plan_window_id = $1
    `,
    [planId],
  );

  for (const supervisorId of supervisorIds) {
    const sid = Number(supervisorId);

    if (!Number.isInteger(sid)) {
      console.warn(`⚠️ Invalid supervisor ID: ${supervisorId}`);
      continue;
    }

    await pool.query(
      `
      INSERT INTO duty_pool (plan_window_id, supervisor_id)
      SELECT $1, s.id
      FROM supervisors s
      WHERE s.id = $2 AND s.active = TRUE
      ON CONFLICT DO NOTHING
      `,
      [planId, sid],
    );
  }
}

// =====================================================
// جلب Duty Pool
// =====================================================

async function getDutyPool(planId) {
  const result = await pool.query(
    `
    SELECT
      dp.supervisor_id,
      s.name AS supervisor_name
    FROM duty_pool dp
    JOIN supervisors s
      ON s.id = dp.supervisor_id
    WHERE dp.plan_window_id = $1
      AND s.active = TRUE
    ORDER BY s.id
    `,
    [planId],
  );

  return result.rows;
}
// =====================================================
// Preassignments
// =====================================================

async function savePreassignments(planId, items = []) {
  await pool.query(
    `
    DELETE FROM preassignments
    WHERE plan_id = $1
    `,
    [planId],
  );

  for (const item of items) {
    const sessionGroupId = Number(item.sessionGroupId);

    const supervisorId = Number(item.supervisorId);

    if (!Number.isInteger(sessionGroupId)) {
      console.warn(`⚠️ Invalid session group ID: ${item.sessionGroupId}`);
      continue;
    }

    if (!Number.isInteger(supervisorId)) {
      console.warn(`⚠️ Invalid supervisor ID: ${item.supervisorId}`);
      continue;
    }

    // التأكد أن Session Group موجود
    const groupCheck = await pool.query(
      `
      SELECT id
      FROM session_groups
      WHERE id = $1
      `,
      [sessionGroupId],
    );

    if (groupCheck.rowCount === 0) {
      console.warn(`⚠️ Session group ${sessionGroupId} does not exist`);
      continue;
    }

    // التأكد أن Supervisor موجود
    const supervisorCheck = await pool.query(
      `
      SELECT id
      FROM supervisors
      WHERE id = $1
        AND active = TRUE
      `,
      [supervisorId],
    );

    if (supervisorCheck.rowCount === 0) {
      console.warn(`⚠️ Supervisor ${supervisorId} does not exist or inactive`);
      continue;
    }

    await pool.query(
      `
      INSERT INTO preassignments (
        plan_id,
        session_group_id,
        supervisor_id
      )
      VALUES ($1, $2, $3)
      ON CONFLICT DO NOTHING
      `,
      [planId, sessionGroupId, supervisorId],
    );
  }
}

// =====================================================
// Affinities
// Professor -> Supervisor
// =====================================================

async function saveAffinities(planId, items = []) {
  console.log("========================================");
  console.log("🔗 SAVING PROFESSOR AFFINITIES");
  console.log("📌 Plan ID:", planId);
  console.log("📌 Received items:", items);
  console.log("========================================");

  await pool.query(
    `
    DELETE FROM affinities
    WHERE plan_id = $1
    `,
    [planId],
  );

  if (!Array.isArray(items) || !items.length) {
    console.log("ℹ️ No affinities to save.");
    return [];
  }

  const saved = [];

  for (const item of items) {
    try {
      // =====================================================
      // Professor ID
      // =====================================================

      let professorId = Number(item.professorId ?? item.professor_id ?? NaN);

      // =====================================================
      // Professor Name
      // =====================================================

      let professorName = String(
        item.professorName ?? item.professor_name ?? item.name ?? "",
      )
        .trim()
        .replace(/\s+/g, " ");

      // =====================================================
      // Supervisor ID
      // =====================================================

      const supervisorId = Number(
        item.supervisorId ?? item.supervisor_id ?? NaN,
      );

      // =====================================================
      // Validate Supervisor
      // =====================================================

      if (!Number.isInteger(supervisorId)) {
        console.warn("⚠️ Invalid supervisor ID:", supervisorId, item);
        continue;
      }

      const supervisorCheck = await pool.query(
        `
        SELECT id, name
        FROM supervisors
        WHERE id = $1
          AND active = TRUE
        `,
        [supervisorId],
      );

      if (supervisorCheck.rowCount === 0) {
        console.warn(
          `⚠️ Supervisor ${supervisorId} does not exist or inactive`,
        );
        continue;
      }

      // =====================================================
      // إذا لم يصل Professor ID
      // نبحث عنه بالاسم
      // =====================================================

      if (!Number.isInteger(professorId)) {
        if (!professorName) {
          console.warn(
            "⚠️ Affinity ignored: no professor ID and no professor name.",
            item,
          );
          continue;
        }

        const professorByName = await pool.query(
          `
          SELECT id, name
          FROM professors
          WHERE LOWER(TRIM(name)) =
                LOWER(TRIM($1))
          ORDER BY id
          LIMIT 1
          `,
          [professorName],
        );

        if (professorByName.rowCount === 0) {
          console.warn(`⚠️ Professor not found by name: "${professorName}"`);
          continue;
        }

        professorId = Number(professorByName.rows[0].id);

        professorName = professorByName.rows[0].name;
      }

      // =====================================================
      // تأكيد أن الأستاذ موجود
      // =====================================================

      const professorCheck = await pool.query(
        `
        SELECT id, name
        FROM professors
        WHERE id = $1
        `,
        [professorId],
      );

      if (professorCheck.rowCount === 0) {
        console.warn(`⚠️ Professor ${professorId} does not exist`);
        continue;
      }

      const professor = professorCheck.rows[0];

      const canonicalProfessorName = String(professor.name || professorName)
        .trim()
        .replace(/\s+/g, " ");

      // =====================================================
      // حفظ Affinity
      // =====================================================

      const insertResult = await pool.query(
        `
        INSERT INTO affinities (
          plan_id,
          name,
          professor_id,
          crn,
          supervisor_id
        )
        VALUES ($1, $2, $3, $4, $5)
        RETURNING *
        `,
        [
          planId,
          canonicalProfessorName,
          professorId,
          item.crn ?? null,
          supervisorId,
        ],
      );

      const savedAffinity = insertResult.rows[0];

      saved.push(savedAffinity);

      console.log("✅ Affinity saved:", {
        planId,
        professorId,
        professorName: canonicalProfessorName,
        supervisorId,
        crn: item.crn ?? null,
      });
    } catch (error) {
      console.error("❌ Error saving affinity:", item, error);
    }
  }

  console.log("========================================");
  console.log(`🔗 Affinities saved: ${saved.length}/${items.length}`);
  console.log("========================================");

  return saved;
}

const normalizeRoomDate = (value) => {
  const m = String(value ?? "")
    .trim()
    .match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[1]}-${m[2]}-${m[3]}` : null;
};

async function saveRoomAssignments(planId, items = []) {
  console.log("🏠 SAVING ROOM ASSIGNMENTS:", planId, items.length, items[0]);
  await pool.query(`DELETE FROM room_assignments WHERE plan_id = $1`, [planId]);

  if (!Array.isArray(items) || !items.length) return [];

  const validRoomNumbers = await getActiveRoomNumbers();

  const saved = [];

  for (const item of items) {
    try {
      let professorId = Number(item.professorId ?? item.professor_id ?? NaN);
      let professorName = String(
        item.professorName ?? item.professor_name ?? item.name ?? "",
      )
        .trim()
        .replace(/\s+/g, " ");

      const roomNumber = String(
        item.roomNumber ?? item.room_number ?? "",
      ).trim();

      if (!validRoomNumbers.has(roomNumber)) {
        console.warn("⚠️ Invalid room number:", roomNumber, item);
        continue;
      }

      const assignmentDate = normalizeRoomDate(item.date);
      const periodLabel =
        String(item.period ?? item.period_label ?? "").trim() || null;

      if (!Number.isInteger(professorId)) {
        if (!professorName) continue;

        const byName = await pool.query(
          `SELECT id, name FROM professors
           WHERE LOWER(TRIM(name)) = LOWER(TRIM($1))
           ORDER BY id LIMIT 1`,
          [professorName],
        );
        if (byName.rowCount === 0) continue;

        professorId = Number(byName.rows[0].id);
        professorName = byName.rows[0].name;
      }

      const professorCheck = await pool.query(
        `SELECT id, name FROM professors WHERE id = $1`,
        [professorId],
      );
      if (professorCheck.rowCount === 0) continue;

      const canonicalName = String(professorCheck.rows[0].name || professorName)
        .trim()
        .replace(/\s+/g, " ");

      const insertResult = await pool.query(
        `
  INSERT INTO room_assignments
    (plan_id, professor_id, name, room_number, date, period_label, pinned)
  VALUES ($1, $2, $3, $4, $5, $6, $7)
  ON CONFLICT (plan_id, professor_id, date, period_label)
  DO UPDATE SET
    name = EXCLUDED.name,
    room_number = EXCLUDED.room_number,
    pinned = EXCLUDED.pinned
  RETURNING *
  `,
        [
          planId,
          professorId,
          canonicalName,
          roomNumber,
          assignmentDate,
          periodLabel,
          item.pinned === true,
        ],
      );

      saved.push(insertResult.rows[0]);
    } catch (error) {
      console.error("❌ Error saving room assignment:", item, error);
    }
  }

  console.log(`🏠 Room assignments saved: ${saved.length}/${items.length}`);
  return saved;
}

async function getRoomAssignments(planId) {
  const result = await pool.query(
    `
    SELECT
    ra.id,
    ra.plan_id,
    ra.professor_id,
    ra.name,
    ra.room_number,
      ra.pinned,
    to_char(ra.date, 'YYYY-MM-DD') AS date,
    ra.period_label,
    p.name AS professor_name
  FROM room_assignments ra
  LEFT JOIN professors p
    ON p.id = ra.professor_id
  WHERE ra.plan_id = $1
  ORDER BY ra.professor_id, ra.date, ra.period_label
    `,
    [planId],
  );

  return result.rows;
}

// Auto Room Assignments (من محرك التوزيع — Conflict-Free)
// =====================================================

async function saveAutoRoomAssignments(planId, assignments = []) {
  if (!Array.isArray(assignments) || !assignments.length) return;

  let saved = 0;
  let failed = 0;

  for (const item of assignments) {
    if (item.professorId == null) continue;

    try {
      await pool.query(
        `
        INSERT INTO room_assignments
          (plan_id, professor_id, name, room_number, date, period_label)
        VALUES ($1, $2, $3, $4, $5, $6)
        ON CONFLICT (plan_id, professor_id, date, period_label)
        DO UPDATE SET
          room_number = EXCLUDED.room_number,
          name = EXCLUDED.name
        `,
        [
          planId,
          item.professorId,
          item.professorName ?? null,
          item.roomNumber,
          item.date,
          item.period,
        ],
      );

      saved++;
    } catch (error) {
      failed++;
      console.error(
        `❌ Failed to save room assignment for professor ${item.professorId} (room "${item.roomNumber}"):`,
        error.message,
      );
    }
  }

  console.log(
    `🏠 Auto room assignments saved: ${saved}/${assignments.length} (failed: ${failed})`,
  );
}
async function replaceRoomAssignments(planId, inputRows = []) {
  if (!Array.isArray(inputRows) || !inputRows.length) return;

  const seen = new Set();
  const uniqueRows = [];

  for (const r of inputRows) {
    const k = `${r.date}|${r.period_label}|${r.room_number}`;
    if (seen.has(k)) {
      console.warn("⚠️ Duplicate room slot skipped:", k, r.name);
      continue;
    }
    seen.add(k);
    uniqueRows.push(r);
  }

  const client = await pool.connect();

  try {
    await client.query("BEGIN");
    await client.query(`DELETE FROM room_assignments WHERE plan_id = $1`, [
      planId,
    ]);

    let saved = 0;
    let failed = 0;

    for (const r of uniqueRows) {
      try {
        await client.query(
          `
          INSERT INTO room_assignments
            (plan_id, professor_id, name, room_number, date, period_label, pinned)
          VALUES ($1, $2, $3, $4, $5, $6, $7)
          ON CONFLICT (plan_id, professor_id, date, period_label)
          DO UPDATE SET room_number = EXCLUDED.room_number, pinned = EXCLUDED.pinned
          `,
          [
            planId,
            r.professor_id,
            r.name ?? "",
            r.room_number,
            r.date,
            r.period_label,
            r.pinned === true,
          ],
        );
        saved++;
      } catch (error) {
        failed++;
        console.error(
          `❌ Failed to insert room row (room "${r.room_number}"):`,
          error.message,
        );
      }
    }

    await client.query("COMMIT");
    console.log(
      `🏠 Room assignments replaced: ${saved}/${uniqueRows.length} (failed: ${failed})`,
    );
  } catch (error) {
    await client.query("ROLLBACK");
    throw error;
  } finally {
    client.release();
  }
}
// =====================================================
// Update Plan Status (Accept / Reject)
// =====================================================

async function updatePlanStatusRow(planId, status) {
  const allowedStatuses = ["draft", "accepted", "rejected"];

  if (!allowedStatuses.includes(status)) {
    throw new Error(
      `Invalid status "${status}". Must be one of: ${allowedStatuses.join(", ")}`,
    );
  }

  const result = await pool.query(
    `
    UPDATE plans
    SET status = $1
    WHERE id = $2
    RETURNING *
    `,
    [status, planId],
  );

  if (result.rowCount === 0) {
    return null;
  }

  return result.rows[0];
}

// =====================================================
// Plan Context
// =====================================================

async function getPlanContext(planId, db = pool) {
  // ---------------------------------------------------
  // 1. الخطة
  // ---------------------------------------------------

  const planResult = await db.query(
  `
  SELECT
    p.*,
    s.name AS semester_name,
    s.code AS semester_code,
    s.is_active AS semester_is_active
  FROM plans p
  JOIN semesters s
    ON s.id = p.semester_id
  WHERE p.id = $1
  `,
  [planId],
);

  if (planResult.rowCount === 0) {
    throw new Error(`Plan ${planId} not found`);
  }

  const plan = planResult.rows[0];

  // ---------------------------------------------------
  // 2. Session Groups
  // ---------------------------------------------------
  const sessionsResult = await db.query(
    `
  SELECT
    sg.*,
    p.name AS professor_name,
      p.phone AS professor_phone   
  FROM session_groups sg
  LEFT JOIN professors p
    ON p.id = sg.professor_id
  WHERE sg.excel_batch_id = $1
    AND sg.date BETWEEN $2 AND $3
  ORDER BY
    sg.date,
    sg.period_label,
    sg.id
  `,
    [plan.excel_batch_id, plan.date_from, plan.date_to],
  );

  // ---------------------------------------------------
  // 3. Supervisors
  // ---------------------------------------------------

  const supervisorsResult = await db.query(
    `
    SELECT *
    FROM supervisors
    WHERE active = TRUE
    ORDER BY id
    `,
  );

  // ---------------------------------------------------
  // 4. Duty Pool
  // ---------------------------------------------------

  const dutyPoolResult = await db.query(
    `
    SELECT
      dp.supervisor_id,
      s.name AS supervisor_name
    FROM duty_pool dp
    JOIN supervisors s
      ON s.id = dp.supervisor_id
      WHERE dp.plan_window_id = $1
      AND s.active = TRUE
    ORDER BY s.id
    `,
    [planId],
  );

  // ---------------------------------------------------
  // 5. Preassignments
  // ---------------------------------------------------

  const preResult = await db.query(
    `
    SELECT
      pa.*,
      s.name AS supervisor_name
    FROM preassignments pa
    LEFT JOIN supervisors s
      ON s.id = pa.supervisor_id
    WHERE pa.plan_id = $1
    `,
    [planId],
  );

  // ---------------------------------------------------
  // 7. Locks
  // ---------------------------------------------------

  const locksResult = await db.query(
    `
    SELECT
      al.*,
      s.name AS supervisor_name
    FROM assignment_locks al
    LEFT JOIN supervisors s
      ON s.id = al.supervisor_id
    WHERE al.plan_id = $1
    `,
    [planId],
  );

  // ---------------------------------------------------
  // 8. Affinities
  // ---------------------------------------------------

  const affResult = await db.query(
    `
  SELECT
    a.id,
    a.plan_id,
    a.professor_id,
    a.name,
    a.crn,
    a.supervisor_id,
    p.name AS professor_name,
    s.name AS supervisor_name
  FROM affinities a
  LEFT JOIN professors p
    ON p.id = a.professor_id
  LEFT JOIN supervisors s
    ON s.id = a.supervisor_id
  WHERE a.plan_id = $1
  ORDER BY a.professor_id, a.id
  `,
    [planId],
  );

  // ---------------------------------------------------
  // 9. Room Assignments
  // ---------------------------------------------------

  const roomsResult = await db.query(
    `
   SELECT
    ra.id,
    ra.plan_id,
    ra.professor_id,
    ra.name,
    ra.room_number,
     ra.pinned,
    to_char(ra.date, 'YYYY-MM-DD') AS date,
    ra.period_label,
    p.name AS professor_name
  FROM room_assignments ra
  LEFT JOIN professors p
    ON p.id = ra.professor_id
  WHERE ra.plan_id = $1
  ORDER BY ra.professor_id, ra.date, ra.period_label
    `,
    [planId],
  );

  return {
    plan,
    groups: sessionsResult.rows,
    supervisors: supervisorsResult.rows,
    dutyPool: dutyPoolResult.rows,
    pre: preResult.rows,
    locks: locksResult.rows,
    affinities: affResult.rows,
    aff: affResult.rows,
    rooms: roomsResult.rows,
  };
}

// =====================================================
// Fetch Plan
// =====================================================

async function fetchPlan(
  planId,
  db = pool,
  { ignoreSnapshot = false } = {}
) {
  if (!ignoreSnapshot) {
    const snapshot = await db.query(
      `
      SELECT ps.payload
      FROM plan_snapshots ps
      JOIN semesters s
        ON s.id = ps.semester_id
      WHERE ps.plan_id = $1
        AND s.is_active = FALSE
      `,
      [planId]
    );

    if (snapshot.rowCount > 0) {
      return snapshot.rows[0].payload;
    }
  }

  const ctx = await getPlanContext(planId, db);
  const assignmentsResult = await db.query(
    `
    SELECT
      a.id,
      a.plan_id,
      a.session_group_id,
      a.supervisor_id,

      s.name AS supervisor_name,

      sg.crn,
      COALESCE(sg.course_name, c.name) AS course_name,
      sg.date,
      sg.period_label,
      sg.time_from,
      sg.time_to,
      sg.required_supervisors,
      sg.sessions,

      sg.professor_id,
      p.name AS professor_name,
      p.phone AS professor_phone, 

      ra.room_number

    FROM assignments a

    JOIN supervisors s
      ON s.id = a.supervisor_id

    JOIN session_groups sg
      ON sg.id = a.session_group_id

    LEFT JOIN courses c
      ON c.crn = sg.crn

    LEFT JOIN professors p
      ON p.id = sg.professor_id

    LEFT JOIN LATERAL (
      SELECT r.room_number
      FROM room_assignments r
      WHERE r.plan_id = a.plan_id
        AND r.professor_id = sg.professor_id
        AND (
          r.date IS NULL
          OR (r.date = sg.date AND r.period_label = sg.period_label)
        )
      ORDER BY (r.date IS NULL) ASC, r.id
      LIMIT 1
    ) ra ON TRUE

    WHERE a.plan_id = $1

    ORDER BY
      sg.date,
      sg.period_label,
      sg.id,
      a.id
    `,
    [planId],
  );

  return {
    ...ctx,
    assignments: assignmentsResult.rows,
    status: ctx.plan?.status ?? "draft",
  };
}

// =====================================================
// Locks
// =====================================================

async function lockRow(planId, sessionGroupId, supervisorId) {
  await pool.query(
    `
    INSERT INTO assignment_locks (
      plan_id,
      session_group_id,
      supervisor_id
    )
    VALUES ($1, $2, $3)
    ON CONFLICT (plan_id, session_group_id)
    DO UPDATE SET
      supervisor_id = EXCLUDED.supervisor_id
    `,
    [planId, sessionGroupId, supervisorId],
  );
}

async function unlockRow(planId, sessionGroupId) {
  await pool.query(
    `
    DELETE FROM assignment_locks
    WHERE plan_id = $1
      AND session_group_id = $2
    `,
    [planId, sessionGroupId],
  );
}

// =====================================================
// Assignments
// =====================================================

async function clearAssignments(planId) {
  await pool.query(
    `
    DELETE FROM assignments
    WHERE plan_id = $1
    `,
    [planId],
  );
}

// =====================================================
// Move Assignment
// =====================================================

async function moveAssignmentSvc(
  planId,
  { fromSupervisorId, toSupervisorId, sessionGroupId, force = false },
) {
  const groupId = Number(sessionGroupId);
  const fromId = Number(fromSupervisorId);
  const toId = Number(toSupervisorId);

  // =====================================================
  // 1️⃣ التحقق من IDs
  // =====================================================

  if (!Number.isInteger(groupId)) {
    throw new Error("Invalid sessionGroupId");
  }

  if (!Number.isInteger(fromId)) {
    throw new Error("Invalid fromSupervisorId");
  }

  if (!Number.isInteger(toId)) {
    throw new Error("Invalid toSupervisorId");
  }

  if (!planId) {
    throw new Error("Invalid planId");
  }

  // =====================================================
  // 2️⃣ التحقق من الـ Session Group
  // =====================================================

  const groupResult = await pool.query(
    `
    SELECT
      sg.id,
      sg.professor_id
    FROM session_groups sg
    WHERE sg.id = $1
    `,
    [groupId],
  );

  if (groupResult.rowCount === 0) {
    throw new Error(`Session Group ${groupId} does not exist`);
  }

  const professorId = groupResult.rows[0].professor_id;

  // =====================================================
  // 3️⃣ التحقق من الـ Affinity
  // =====================================================

  const affinityResult = await pool.query(
    `
    SELECT
      a.supervisor_id,
      a.name,
      a.professor_id
    FROM affinities a
    WHERE a.plan_id = $1
      AND a.professor_id = $2
    LIMIT 1
    `,
    [planId, professorId],
  );

  if (affinityResult.rowCount > 0) {
    const affinitySupervisorId = Number(affinityResult.rows[0].supervisor_id);

    if (affinitySupervisorId !== toId && !force) {
      throw new Error(
        `Professor is assigned to supervisor ${affinitySupervisorId} by affinity`,
      );
    }
  }

  // =====================================================
  // 4️⃣ التأكد من الـ Assignment الحالي
  // =====================================================

  const currentAssignmentResult = await pool.query(
    `
    SELECT
      supervisor_id
    FROM assignments
    WHERE plan_id = $1
      AND session_group_id = $2
    LIMIT 1
    `,
    [planId, groupId],
  );

  if (currentAssignmentResult.rowCount === 0) {
    throw new Error(`No assignment found for session group ${groupId}`);
  }

  const currentSupervisorId = Number(
    currentAssignmentResult.rows[0].supervisor_id,
  );

  console.log("👤 Current Supervisor:", currentSupervisorId);
  console.log("👤 From Supervisor:", fromId);
  console.log("👤 To Supervisor:", toId);

  // =====================================================
  // 5️⃣ التأكد أن fromSupervisorId صحيح
  // =====================================================

  if (currentSupervisorId !== fromId) {
    throw new Error(
      `Current assignment belongs to supervisor ${currentSupervisorId}, not ${fromId}`,
    );
  }

  // =====================================================
  // 6️⃣ إذا نفس المشرف، لا داعي للتعديل
  // =====================================================

  if (fromId === toId) {
    return;
  }

  // =====================================================
  // 7️⃣ حذف الـ Assignment القديم
  // =====================================================

  await pool.query(
    `
    DELETE FROM assignments
    WHERE plan_id = $1
      AND session_group_id = $2
      AND supervisor_id = $3
    `,
    [planId, groupId, fromId],
  );

  // =====================================================
  // 8️⃣ إضافة المشرف الجديد
  // =====================================================

  await pool.query(
    `
    INSERT INTO assignments (
      plan_id,
      session_group_id,
      supervisor_id
    )
    VALUES ($1, $2, $3)
    `,
    [planId, groupId, toId],
  );

  // =====================================================
  // 9️⃣ التعديل اليدوي يعتبر Lock
  // =====================================================

  await lockRow(planId, groupId, toId);

  console.log("✅ Assignment moved successfully");
}

// =====================================================
// Statistics
// =====================================================

async function planStats(planId) {
  const distributionResult = await pool.query(
    `
      SELECT
        s.id AS supervisor_id,
        s.name AS supervisor_name,

        COUNT(a.id) AS assignments,

        COUNT(
          DISTINCT g.date || '|' || g.period_label
        ) AS working_slots

      FROM supervisors s

      LEFT JOIN assignments a
        ON a.supervisor_id = s.id
        AND a.plan_id = $1

      LEFT JOIN session_groups g
        ON g.id = a.session_group_id

      WHERE s.active = TRUE

      GROUP BY
        s.id,
        s.name

      ORDER BY
        s.id
      `,
    [planId],
  );

  return {
    distribution: distributionResult.rows,
  };
}

// =====================================================
// جلب جميع الخطط السابقة
// =====================================================
async function getAllPlans(semesterId = null) {
  const result = await pool.query(
    `
    SELECT
      p.id,
      p.name,
      p.excel_batch_id,
      p.date_from,
      p.date_to,
      p.category,
      p.status,
      p.created_at,
      p.semester_id,

      COALESCE(
        NULLIF(
          (
            SELECT COUNT(DISTINCT dp.supervisor_id)
            FROM duty_pool dp
            WHERE dp.plan_window_id = p.id
          ),
          0
        ),
        (
          SELECT COUNT(DISTINCT a.supervisor_id)
          FROM assignments a
          WHERE a.plan_id = p.id
        )
      ) AS supervisor_count,

      (
        SELECT COUNT(*)
        FROM assignments a
        WHERE a.plan_id = p.id
      ) AS assignment_count

    FROM plans p

    WHERE p.deleted_at IS NULL

      AND p.semester_id = COALESCE(
        $1::int,
        (
          SELECT id
          FROM semesters
          WHERE is_active = TRUE
        )
      )

    ORDER BY
      p.created_at DESC,
      p.id DESC
    `,
    [semesterId],
  );

  return result.rows;
}

async function saveAssignments(planId, assignments = []) {
  await clearAssignments(planId);

  for (const assignment of assignments) {
    const sessionGroupId = Number(assignment.session_group_id);

    const supervisorId = Number(assignment.supervisor_id);

    if (!Number.isInteger(sessionGroupId)) {
      console.warn("⚠️ Invalid session_group_id:", assignment);
      continue;
    }

    if (!Number.isInteger(supervisorId)) {
      console.warn("⚠️ Invalid supervisor_id:", assignment);
      continue;
    }

    await pool.query(
      `
      INSERT INTO assignments
        (plan_id, session_group_id, supervisor_id)
      VALUES
        ($1, $2, $3)
      ON CONFLICT DO NOTHING
      `,
      [planId, sessionGroupId, supervisorId],
    );
  }

  console.log(`💾 SAVED ASSIGNMENTS: ${assignments.length}`);
}

// =====================================================
// حذف خطة كاملة
// =====================================================

async function deletePlanSvc(planId) {
  const { rows } = await pool.query(
    `UPDATE plans SET deleted_at = NOW()
     WHERE id = $1 AND deleted_at IS NULL
     RETURNING id, deleted_at`,
    [planId],
  );

  if (!rows.length) {
    const error = new Error("الخطة غير موجودة.");
    error.status = 404;
    throw error;
  }

  return rows[0];
}

async function getDeletedPlansSvc(semesterId = null) {
  const result = await pool.query(
    `
    SELECT
      p.id,
      p.name,
      p.excel_batch_id,
      p.date_from,
      p.date_to,
      p.category,
      p.status,
      p.created_at,
      p.deleted_at,
      p.semester_id,

      (
        SELECT COUNT(DISTINCT a.supervisor_id)
        FROM assignments a
        WHERE a.plan_id = p.id
      ) AS supervisor_count,

      (
        SELECT COUNT(*)
        FROM assignments a
        WHERE a.plan_id = p.id
      ) AS assignment_count

    FROM plans p

    WHERE p.deleted_at IS NOT NULL

      AND p.semester_id = COALESCE(
        $1::int,
        (
          SELECT id
          FROM semesters
          WHERE is_active = TRUE
        )
      )

    ORDER BY
      p.deleted_at DESC,
      p.id DESC
    `,
    [semesterId],
  );

  return result.rows;
}

async function restorePlanSvc(planId) {
  const { rows } = await pool.query(
    `UPDATE plans SET deleted_at = NULL
     WHERE id = $1 AND deleted_at IS NOT NULL
     RETURNING id, name, status`,
    [planId],
  );

  if (!rows.length) {
    const error = new Error("الخطة غير موجودة ضمن المحذوفات.");
    error.status = 404;
    throw error;
  }

  return rows[0];
}

// =====================================================
// إحصائيات المشرفين في جميع الخطط المقبولة
// =====================================================
async function getAcceptedSupervisorStatsSvc(
  semesterId = null,
  db = pool,
  { ignoreSnapshot = false } = {}
) {

  if (semesterId !== null && !ignoreSnapshot) {
  const snapshot = await db.query(
    `
    SELECT ss.supervisor_stats
    FROM semester_snapshots ss
    JOIN semesters s
      ON s.id = ss.semester_id
    WHERE ss.semester_id = $1
      AND s.is_active = FALSE
    `,
    [semesterId]
  );

  if (snapshot.rowCount > 0) {
    return snapshot.rows[0].supervisor_stats;
  }
}
    const { rows } = await db.query(
    `
    WITH per_plan AS (
      SELECT
        a.supervisor_id,
        a.plan_id,
        p.date_from,
        p.date_to,
        p.category,

        COUNT(
          DISTINCT (sg.date, sg.period_label)
        ) AS periods,

        COUNT(a.id) AS assignments

      FROM assignments a

      JOIN plans p
        ON p.id = a.plan_id

      JOIN session_groups sg
        ON sg.id = a.session_group_id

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

      GROUP BY
        a.supervisor_id,
        a.plan_id,
        p.date_from,
        p.date_to,
        p.category
    )

    SELECT
      s.id AS supervisor_id,
      s.name AS supervisor_name,

      SUM(pp.periods)::int AS total_periods,

      SUM(pp.assignments)::int AS total_assignments,

      COUNT(*)::int AS accepted_plans,

      json_agg(
        json_build_object(
          'plan_id', pp.plan_id,
          'date_from', pp.date_from,
          'date_to', pp.date_to,
          'category', pp.category,
          'periods', pp.periods,
          'assignments', pp.assignments
        )
        ORDER BY pp.date_from
      ) AS plans

    FROM per_plan pp

    JOIN supervisors s
      ON s.id = pp.supervisor_id

    GROUP BY s.id, s.name

    ORDER BY total_periods DESC, s.name
    `,
    [semesterId],
  );

  return rows;
}

// =====================================================
// Delete Assignments (Bulk)
// =====================================================

async function deleteAssignmentsSvc(planId, sessionGroupIds = []) {
  const ids = sessionGroupIds.map(Number).filter(Number.isInteger);

  if (!ids.length) {
    return { deleted: 0, sessionGroupIds: [] };
  }

  const result = await pool.query(
    `
    DELETE FROM assignments
    WHERE plan_id = $1
      AND session_group_id = ANY($2::int[])
    RETURNING session_group_id
    `,
    [planId, ids],
  );

  await pool.query(
    `
    DELETE FROM assignment_locks
    WHERE plan_id = $1
      AND session_group_id = ANY($2::int[])
    `,
    [planId, ids],
  );

  return {
    deleted: result.rowCount,
    sessionGroupIds: result.rows.map((r) => r.session_group_id),
  };
}

// =====================================================
// Move Assignments To Another Plan (Bulk)
// =====================================================

async function moveAssignmentsToPlanSvc(
  fromPlanId,
  targetPlanId,
  sessionGroupIds = [],
) {
  const ids = sessionGroupIds.map(Number).filter(Number.isInteger);

  if (!ids.length) {
    return { moved: 0, skipped: [] };
  }

  if (String(fromPlanId) === String(targetPlanId)) {
    const err = new Error("لا يمكن نقل الصفوف لنفس الخطة.");
    err.status = 400;
    throw err;
  }

  const targetCheck = await pool.query(
    `SELECT id FROM plans WHERE id = $1 AND status = 'accepted' AND deleted_at IS NULL`,
    [targetPlanId],
  );

  if (!targetCheck.rowCount) {
    const err = new Error("الخطة الهدف غير موجودة أو غير مقبولة.");
    err.status = 404;
    throw err;
  }

  const client = await pool.connect();
  let moved = 0;
  const skipped = [];

  try {
    await client.query("BEGIN");

    await client.query(`
  LOCK TABLE semesters IN SHARE MODE
`);

    const semesterCheck = await client.query(
      `
  SELECT
    source.semester_id AS source_semester,
    target.semester_id AS target_semester,
    s.is_active

  FROM plans source

  JOIN plans target
    ON target.id = $2

  JOIN semesters s
    ON s.id = source.semester_id

  WHERE source.id = $1
    AND source.deleted_at IS NULL
    AND target.deleted_at IS NULL
    AND target.status = 'accepted'

  FOR UPDATE OF source, target
  `,
      [fromPlanId, targetPlanId],
    );

    const semester = semesterCheck.rows[0];

    if (
      !semester ||
      !semester.is_active ||
      semester.source_semester !== semester.target_semester
    ) {
      const error = new Error(
        "لا يمكن نقل التعيينات بين فصلين مختلفين أو تعديل فصل مؤرشف",
      );

      error.status = 409;
      throw error;
    }

    for (const sessionGroupId of ids) {
      const current = await client.query(
        `
        SELECT supervisor_id
        FROM assignments
        WHERE plan_id = $1 AND session_group_id = $2
        LIMIT 1
        `,
        [fromPlanId, sessionGroupId],
      );

      if (!current.rowCount) {
        skipped.push(sessionGroupId);
        continue;
      }

      const supervisorId = current.rows[0].supervisor_id;

      await client.query(
        `
        DELETE FROM assignments
        WHERE plan_id = $1 AND session_group_id = $2
        `,
        [fromPlanId, sessionGroupId],
      );

      await client.query(
        `
        DELETE FROM assignment_locks
        WHERE plan_id = $1 AND session_group_id = $2
        `,
        [fromPlanId, sessionGroupId],
      );

      await client.query(
        `
        INSERT INTO assignments (plan_id, session_group_id, supervisor_id)
        VALUES ($1, $2, $3)
        ON CONFLICT DO NOTHING
        `,
        [targetPlanId, sessionGroupId, supervisorId],
      );

      moved++;
    }

    await client.query("COMMIT");
  } catch (error) {
    await client.query("ROLLBACK");
    throw error;
  } finally {
    client.release();
  }

  return { moved, skipped };
}

// =====================================================
// Update Session Group fields (Edit all columns)
// =====================================================

// نفس منطق excel.js: الوقت بدون AM/PM يُعتبر مسائيًا
function normalizeTime24(value) {
  const str = String(value ?? "").trim();
  if (!str) return "";

  const match = str.match(
    /^(\d{1,2}):(\d{2})(?::\d{2})?\s*([AaPp]\.?[Mm]\.?|ص|م)?$/,
  );
  if (!match) return null; // صيغة غير صالحة

  let hour = Number(match[1]);
  const marker = (match[3] || "").toLowerCase().replace(/\./g, "");

  if (marker === "am" || marker === "ص") {
    if (hour === 12) hour = 0;
  } else if (marker === "pm" || marker === "م") {
    if (hour < 12) hour += 12;
  } else if (hour < 12) {
    hour += 12;
  }

  return `${String(hour).padStart(2, "0")}:${match[2]}:00`;
}

async function updateSessionGroupSvc(planId, sessionGroupId, fields = {}) {
  const badRequest = (message, status = 400) => {
    const err = new Error(message);
    err.status = status;
    return err;
  };

  const client = await pool.connect();

  try {
    await client.query("BEGIN");

    // 1) التأكد أن الجلسة تتبع ملف الخطة
    // 1) التأكد أن الجلسة تتبع الخطة (عبر التوزيعات أو عبر ملف الإكسل)
    const sgRes = await client.query(
      `
  SELECT sg.*, to_char(sg.date, 'YYYY-MM-DD') AS date_str
  FROM session_groups sg
  WHERE sg.id = $2
    AND (
      EXISTS (
        SELECT 1 FROM assignments a
        WHERE a.plan_id = $1 AND a.session_group_id = sg.id
      )
      OR EXISTS (
        SELECT 1 FROM plans p
        WHERE p.id = $1 AND p.excel_batch_id = sg.excel_batch_id
      )
    )
  FOR UPDATE OF sg
  `,
      [planId, sessionGroupId],
    );

    if (!sgRes.rowCount) {
      throw badRequest("Session group not found in this plan", 404);
    }

    const old = sgRes.rows[0];

    // 2) أعمدة session_groups
    const sets = [];
    const values = [];
    const add = (column, value) => {
      values.push(value);
      sets.push(`${column} = $${values.length}`);
    };

    if ("crn" in fields) add("crn", fields.crn);
    if ("course_name" in fields) add("course_name", fields.course_name);
    if ("period_label" in fields) add("period_label", fields.period_label);

    if ("date" in fields) {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(fields.date)) {
        throw badRequest("date must be YYYY-MM-DD");
      }
      add("date", fields.date);
    }

    for (const key of ["time_from", "time_to"]) {
      if (key in fields) {
        const normalized = normalizeTime24(fields[key]);
        if (normalized === null) throw badRequest(`Invalid ${key}`);
        add(key, normalized || null);
      }
    }

    if (sets.length) {
      values.push(sessionGroupId);
      await client.query(
        `UPDATE session_groups SET ${sets.join(", ")} WHERE id = $${values.length}`,
        values,
      );
    }

    // 3) بيانات الأستاذ (جدول professors: تؤثر على كل صفوفه وكل الخطط)
    if ("professor_name" in fields || "phone" in fields) {
      if (old.professor_id == null) {
        throw badRequest("This session has no professor to update");
      }

      if ("professor_name" in fields) {
        if (!fields.professor_name)
          throw badRequest("professor_name cannot be empty");

        const dup = await client.query(
          `
          SELECT id FROM professors
          WHERE LOWER(TRIM(name)) = LOWER(TRIM($1)) AND id <> $2
          LIMIT 1
          `,
          [fields.professor_name, old.professor_id],
        );

        if (dup.rowCount) {
          throw badRequest("يوجد أستاذ آخر بنفس هذا الاسم");
        }

        await client.query(`UPDATE professors SET name = $1 WHERE id = $2`, [
          fields.professor_name,
          old.professor_id,
        ]);

        // الاسم المخزّن في الجداول الأخرى
        await client.query(
          `UPDATE affinities SET name = $1 WHERE professor_id = $2`,
          [fields.professor_name, old.professor_id],
        );
        await client.query(
          `UPDATE room_assignments SET name = $1 WHERE professor_id = $2`,
          [fields.professor_name, old.professor_id],
        );
      }

      if ("phone" in fields) {
        await client.query(`UPDATE professors SET phone = $1 WHERE id = $2`, [
          fields.phone || null,
          old.professor_id,
        ]);
      }
    }

    // 4) تغيير التاريخ/الفترة: ننقل قاعة الأستاذ معه
    const dateChanged = "date" in fields && fields.date !== old.date_str;
    const periodChanged =
      "period_label" in fields && fields.period_label !== old.period_label;

    if (old.professor_id != null && (dateChanged || periodChanged)) {
      const newDate = "date" in fields ? fields.date : old.date_str;
      const newPeriod =
        "period_label" in fields ? fields.period_label : old.period_label;

      // إن بقي للأستاذ جلسة أخرى بنفس الفترة القديمة، تبقى القاعة هناك
      const others = await client.query(
        `
        SELECT 1 FROM session_groups
        WHERE excel_batch_id = $1 AND professor_id = $2 AND id <> $3
          AND date = $4::date AND period_label = $5
        LIMIT 1
        `,
        [
          old.excel_batch_id,
          old.professor_id,
          sessionGroupId,
          old.date_str,
          old.period_label,
        ],
      );

      if (!others.rowCount) {
        await client.query(
          `
          UPDATE room_assignments ra
          SET date = $4::date, period_label = $5
          WHERE ra.plan_id = $1 AND ra.professor_id = $2
            AND ra.date = $3::date AND ra.period_label = $6
            AND NOT EXISTS (
              SELECT 1 FROM room_assignments x
              WHERE x.plan_id = ra.plan_id AND x.professor_id = ra.professor_id
                AND x.date = $4::date AND x.period_label = $5
            )
          `,
          [
            planId,
            old.professor_id,
            old.date_str,
            newDate,
            newPeriod,
            old.period_label,
          ],
        );

        // صف قديم بقي بسبب وجود قاعة أصلًا في الفترة الجديدة
        await client.query(
          `
          DELETE FROM room_assignments
          WHERE plan_id = $1 AND professor_id = $2
            AND date = $3::date AND period_label = $4
          `,
          [planId, old.professor_id, old.date_str, old.period_label],
        );
      }
    }

    await client.query("COMMIT");

    const updated = await pool.query(
      `SELECT * FROM session_groups WHERE id = $1`,
      [sessionGroupId],
    );

    return updated.rows[0];
  } catch (error) {
    await client.query("ROLLBACK");

    if (error.code === "23505") {
      error.status = 400;
      error.message = "القيمة الجديدة تتعارض مع سجل موجود (قيمة مكررة).";
    }

    throw error;
  } finally {
    client.release();
  }
}

module.exports = {
  createPlanRow,
  updateSessionGroupSvc,
  saveDutyPool,
  getDutyPool,

  savePreassignments,
  saveAffinities,

  getPlanContext,
  fetchPlan,

  lockRow,
  unlockRow,

  clearAssignments,
  saveAssignments,

  updatePlanStatusRow,

  moveAssignmentSvc,
  saveRoomAssignments,
  getRoomAssignments,
  planStats,
  getAllPlans,
  replaceRoomAssignments,

  saveAutoRoomAssignments,
  deletePlanSvc,
  getAcceptedSupervisorStatsSvc,

  deleteAssignmentsSvc,
  moveAssignmentsToPlanSvc,

  getDeletedPlansSvc,
  restorePlanSvc,
};
