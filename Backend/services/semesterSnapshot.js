
const {
  fetchPlan,
  getAcceptedSupervisorStatsSvc,
} = require("./plan");

async function createSemesterSnapshot(client, semesterId) {
  // ==========================================
  // 1. التأكد من عدم وجود نسخة سابقة
  // ==========================================

  const existing = await client.query(
    `
    SELECT semester_id
    FROM semester_snapshots
    WHERE semester_id = $1
    `,
    [semesterId]
  );

  if (existing.rowCount > 0) {
    const error = new Error(
      "هذا الفصل مؤرشف مسبقًا."
    );

    error.status = 409;
    throw error;
  }

  // ==========================================
  // 2. تثبيت البيانات أثناء أخذ النسخة
  // ==========================================

  await client.query(`
    LOCK TABLE
      plans,
      assignments,
      preassignments,
      affinities,
      assignment_locks,
      room_assignments,
      duty_pool,
      session_groups,
      supervisors,
      professors,
      courses,
      supervisor_initial_stats
    IN SHARE MODE
  `);

  // ==========================================
  // 3. جلب جميع خطط الفصل
  // ==========================================

  const plansResult = await client.query(
    `
    SELECT id
    FROM plans
    WHERE semester_id = $1
    ORDER BY created_at
    `,
    [semesterId]
  );

  // ==========================================
  // 4. حفظ نسخة كاملة من كل خطة
  // ==========================================

  for (const plan of plansResult.rows) {
    const payload = await fetchPlan(
      plan.id,
      client,
      { ignoreSnapshot: true }
    );

    const archivedPayload = {
      ...payload,

      is_archived: true,

      plan: {
        ...payload.plan,
        semester_is_active: false,
      },
    };

    await client.query(
      `
      INSERT INTO plan_snapshots (
        plan_id,
        semester_id,
        payload
      )
      VALUES ($1, $2, $3::jsonb)
      `,
      [
        plan.id,
        semesterId,
        JSON.stringify(archivedPayload),
      ]
    );
  }

  // ==========================================
  // 5. إحصائيات المشرفين
  // ==========================================

  const supervisorStats =
    await getAcceptedSupervisorStatsSvc(
      semesterId,
      client,
      { ignoreSnapshot: true }
    );

  // ==========================================
  // 6. الرصيد الابتدائي
  // ==========================================

  const initialStats = await client.query(
    `
    SELECT
      s.id AS supervisor_id,
      s.name AS supervisor_name,
      i.initial_count,
      i.note
    FROM supervisor_initial_stats i
    JOIN supervisors s
      ON s.id = i.supervisor_id
    WHERE i.semester_id = $1
    ORDER BY s.id
    `,
    [semesterId]
  );

  // ==========================================
  // 7. تقرير التعيينات
  // ==========================================

  const assignmentsReport = await client.query(
    `
    SELECT
      a.plan_id,
      p.status AS plan_status,
      p.category,
      TO_CHAR(sg.date, 'YYYY-MM-DD') AS date,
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

    WHERE p.semester_id = $1
      AND p.status = 'accepted'
      AND p.deleted_at IS NULL

    ORDER BY
      sg.date,
      sg.time_from,
      sg.period_label,
      s.name
    `,
    [semesterId]
  );

  // ==========================================
  // 8. قائمة المشرفين التاريخية
  // ==========================================

  const supervisors = await client.query(`
    SELECT *
    FROM supervisors
    ORDER BY id
  `);

  // ==========================================
  // 9. حفظ النسخة النهائية للفصل
  // ==========================================

  await client.query(
    `
    INSERT INTO semester_snapshots (
      semester_id,
      supervisor_stats,
      initial_stats,
      assignments_report,
      supervisors
    )
    VALUES (
      $1,
      $2::jsonb,
      $3::jsonb,
      $4::jsonb,
      $5::jsonb
    )
    `,
    [
      semesterId,
      JSON.stringify(supervisorStats),
      JSON.stringify(initialStats.rows),
      JSON.stringify(assignmentsReport.rows),
      JSON.stringify(supervisors.rows),
    ]
  );

  return {
    semesterId,
    plansCount: plansResult.rowCount,
    supervisorsCount: supervisors.rowCount,
  };
}

module.exports = {
  createSemesterSnapshot,
};
