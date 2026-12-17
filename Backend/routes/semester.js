const express = require("express");

const Semester = require("../controllers/semester.js");

const semesterRouter = express.Router();

semesterRouter.get(
  "/",
  Semester.getSemesters
);

semesterRouter.get(
  "/active",
  Semester.getActiveSemester
);

semesterRouter.post(
  "/rollover",
  Semester.rolloverSemester
);

module.exports = semesterRouter;