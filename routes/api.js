const express = require('express');
const os = require('os');
const multer = require('multer');
const excelStore = require('../services/excelStore');

const router = express.Router();

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 10 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const allowedExt = /\.(xlsx|xls|csv)$/i;
    if (!allowedExt.test(file.originalname || '')) {
      return cb(new Error('Only .xlsx, .xls, or .csv files are supported.'));
    }
    return cb(null, true);
  },
});

function getLanUrls(port) {
  const interfaces = os.networkInterfaces();
  const urls = [];
  for (const entries of Object.values(interfaces)) {
    if (!entries) continue;
    for (const info of entries) {
      if (info.family === 'IPv4' && !info.internal) {
        urls.push(`http://${info.address}:${port}`);
      }
    }
  }
  return urls;
}

// 1. GET /programs
router.get('/programs', (req, res) => {
  res.json(excelStore.getPrograms());
});

// 2. GET /branches?program=
router.get('/branches', (req, res) => {
  const { program } = req.query;
  res.json(excelStore.getBranches(program));
});

// 3. GET /active-semesters?program=&branch=
router.get('/active-semesters', (req, res) => {
  const { program, branch } = req.query;
  res.json(excelStore.getActiveSemesters(program, branch));
});

// 4. GET /courses?program=&branch=&semester=
router.get('/courses', (req, res) => {
  const { program, branch, semester } = req.query;
  res.json(excelStore.getCourses(program, branch, semester));
});

// 5. GET /timetableselection?program=&branch=&semester=&ecapStudentId=
router.get('/timetableselection', (req, res) => {
  const { program, branch, semester, ecapStudentId } = req.query;
  res.json(excelStore.getTimetableSelection(program, branch, semester, ecapStudentId));
});

// 6. GET /attendance?program=&branch=&semester=&courseCode=&facultyEmpId=&ecapStudentId=
router.get('/attendance', (req, res) => {
  const { program, branch, semester, courseCode, facultyEmpId, ecapStudentId } = req.query;
  res.json(
    excelStore.getAttendance(
      program,
      branch,
      semester,
      courseCode,
      facultyEmpId,
      ecapStudentId
    )
  );
});

// Management endpoints for the simple view page
router.get('/api/status', (req, res) => {
  const port = req.app.get('port') || process.env.PORT || 5000;
  res.json({
    ...excelStore.getStats(),
    lanUrls: getLanUrls(port),
    localUrl: `http://localhost:${port}`,
  });
});

router.get('/api/template', (req, res) => {
  const buffer = excelStore.buildTemplateBuffer();
  res.setHeader(
    'Content-Type',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  );
  res.setHeader(
    'Content-Disposition',
    'attachment; filename="ecap-master-template.xlsx"'
  );
  res.send(buffer);
});

router.get('/api/export', (req, res) => {
  const buffer = excelStore.buildExportBuffer();
  res.setHeader(
    'Content-Type',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  );
  res.setHeader(
    'Content-Disposition',
    'attachment; filename="ecap-master-current.xlsx"'
  );
  res.send(buffer);
});

router.post('/api/upload', upload.single('file'), (req, res, next) => {
  try {
    if (!req.file) {
      return res.status(400).json({ error: 'Please select an Excel or CSV file to upload.' });
    }
    const stats = excelStore.replaceFromBuffer(req.file.buffer, req.file.originalname);
    return res.json({
      message: `Loaded ${stats.totalRows} rows from "${stats.fileName}".`,
      stats,
    });
  } catch (err) {
    err.status = 400;
    return next(err);
  }
});

router.post('/api/reset-seed', (req, res) => {
  const stats = excelStore.resetToSeed();
  res.json({
    message: `Reset to seed dataset (${stats.totalRows} rows).`,
    stats,
  });
});

module.exports = router;
