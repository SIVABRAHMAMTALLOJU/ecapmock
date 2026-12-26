const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const { SEED_CSV, DEFAULT_AS_ON, DEFAULT_CLASSES_CONDUCTED } = require('./seedData');

const DATA_DIR = path.join(__dirname, '..', 'data');
const STORE_PATH = path.join(DATA_DIR, 'master-data.json');

const REQUIRED_COLUMNS = [
  'program',
  'branch',
  'semester',
  'rollNo',
  'studentName',
  'courseCode',
  'courseName',
  'facultyEmpId',
  'facultyName',
];

const OPTIONAL_COLUMNS = ['ecapStudentId', 'asOn', 'classesConducted', 'classesAttended'];
const ALL_COLUMNS = [
  'program',
  'branch',
  'semester',
  'ecapStudentId',
  'rollNo',
  'studentName',
  'courseCode',
  'courseName',
  'facultyEmpId',
  'facultyName',
  'asOn',
  'classesConducted',
  'classesAttended',
];

const HEADER_ALIAS_MAP = ALL_COLUMNS.reduce((acc, col) => {
  acc[col.toLowerCase()] = col;
  return acc;
}, {});

function normalizeHeader(header) {
  return String(header || '')
    .trim()
    .toLowerCase()
    .replace(/[\s_-]+/g, '');
}

function parseSemester(value) {
  const trimmed = String(value ?? '').trim();
  if (/^\d+$/.test(trimmed)) {
    return Number(trimmed);
  }
  return trimmed;
}

function cleanText(value) {
  return String(value ?? '').trim();
}

function pad2(num) {
  return String(num).padStart(2, '0');
}

function parseAsOn(value) {
  if (typeof value === 'number' && value > 0) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed && parsed.y && parsed.m && parsed.d) {
      return `${parsed.y}-${pad2(parsed.m)}-${pad2(parsed.d)}`;
    }
  }
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return `${value.getFullYear()}-${pad2(value.getMonth() + 1)}-${pad2(value.getDate())}`;
  }
  const text = cleanText(value);
  return text || DEFAULT_AS_ON;
}

function parseNonNegativeNumber(value, fieldName, rowNumber, defaultValue) {
  const text = cleanText(value);
  if (text === '') return defaultValue;
  const num = Number(text);
  if (Number.isNaN(num) || num < 0) {
    throw new Error(`Row ${rowNumber} has an invalid ${fieldName}: "${text}"`);
  }
  return num;
}

function computeDefaultAttended(rollNo, courseCode) {
  const key = `${rollNo}:${courseCode}`;
  let hash = 0;
  for (let i = 0; i < key.length; i += 1) {
    hash = (hash * 31 + key.charCodeAt(i)) >>> 0;
  }
  return 24 + (hash % 17);
}

function normalizeFilter(value) {
  if (value === undefined || value === null) return null;
  const trimmed = String(value).trim();
  return trimmed.length > 0 ? trimmed : null;
}

function matchesField(rowValue, filterValue) {
  if (filterValue === null) return true;
  return String(rowValue ?? '').trim().toLowerCase() === filterValue.toLowerCase();
}

function uniqueSortedValues(values) {
  const seen = new Map();
  for (const val of values) {
    const key = String(val).trim().toLowerCase();
    if (!seen.has(key)) {
      seen.set(key, val);
    }
  }
  return Array.from(seen.values()).sort((a, b) => {
    if (typeof a === 'number' && typeof b === 'number') return a - b;
    return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: 'base' });
  });
}

function assignMissingEcapStudentIds(rows) {
  const rollToId = new Map();
  let nextNum = 1001;

  for (const row of rows) {
    const rollKey = cleanText(row.rollNo).toLowerCase();
    const existing = cleanText(row.ecapStudentId);
    if (existing && !rollToId.has(rollKey)) {
      rollToId.set(rollKey, existing);
      const match = /^ECAP(\d+)$/i.exec(existing);
      if (match) {
        nextNum = Math.max(nextNum, Number(match[1]) + 1);
      }
    }
  }

  const uniqueRolls = uniqueSortedValues(
    rows.map((row) => cleanText(row.rollNo)).filter(Boolean)
  );
  for (const roll of uniqueRolls) {
    const rollKey = roll.toLowerCase();
    if (!rollToId.has(rollKey)) {
      rollToId.set(rollKey, `ECAP${nextNum}`);
      nextNum += 1;
    }
  }

  return rows.map((row) => ({
    ...row,
    ecapStudentId: cleanText(row.ecapStudentId) || rollToId.get(cleanText(row.rollNo).toLowerCase()) || '',
  }));
}

function parseBufferToRows(buffer) {
  const workbook = XLSX.read(buffer, { type: 'buffer' });
  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) {
    throw new Error('Uploaded file contains no worksheets.');
  }

  const sheet = workbook.Sheets[firstSheetName];
  const rawMatrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
  if (!rawMatrix.length) {
    throw new Error('Uploaded worksheet is empty.');
  }

  const headerRow = rawMatrix[0];
  const colIndexToField = {};
  const foundFields = new Set();

  headerRow.forEach((cell, idx) => {
    const mapped = HEADER_ALIAS_MAP[normalizeHeader(cell)];
    if (mapped) {
      colIndexToField[idx] = mapped;
      foundFields.add(mapped);
    }
  });

  const missingColumns = REQUIRED_COLUMNS.filter((col) => !foundFields.has(col));
  if (missingColumns.length > 0) {
    throw new Error(`Missing required column(s): ${missingColumns.join(', ')}`);
  }

  const rows = [];
  for (let r = 1; r < rawMatrix.length; r += 1) {
    const rawRow = rawMatrix[r];
    if (!rawRow || rawRow.every((cell) => cleanText(cell) === '')) {
      continue;
    }

    const item = {};
    for (const [idxStr, field] of Object.entries(colIndexToField)) {
      const idx = Number(idxStr);
      const rawVal = rawRow[idx];
      if (field === 'semester') {
        item[field] = parseSemester(rawVal);
      } else if (field === 'asOn') {
        item[field] = parseAsOn(rawVal);
      } else if (field === 'classesConducted' || field === 'classesAttended') {
        item[field] = parseNonNegativeNumber(rawVal, field, r + 1, 0);
      } else {
        item[field] = cleanText(rawVal);
      }
    }

    const emptyRequired = REQUIRED_COLUMNS.filter((col) => cleanText(item[col]) === '');
    if (emptyRequired.length > 0) {
      throw new Error(`Row ${r + 1} is missing value(s) for: ${emptyRequired.join(', ')}`);
    }

    if (!foundFields.has('asOn')) {
      item.asOn = DEFAULT_AS_ON;
    }
    if (!foundFields.has('classesConducted')) {
      item.classesConducted = DEFAULT_CLASSES_CONDUCTED;
    }
    if (!foundFields.has('classesAttended')) {
      item.classesAttended = computeDefaultAttended(item.rollNo, item.courseCode);
    }

    rows.push(item);
  }

  if (rows.length === 0) {
    throw new Error('No valid data rows found below the header row.');
  }

  return assignMissingEcapStudentIds(rows);
}

let state = {
  rows: [],
  meta: {
    fileName: 'seed-data.csv',
    source: 'seed',
    updatedAt: null,
  },
};

function persistState() {
  fs.mkdirSync(DATA_DIR, { recursive: true });
  fs.writeFileSync(STORE_PATH, JSON.stringify(state, null, 2), 'utf8');
}

function initStore() {
  if (fs.existsSync(STORE_PATH)) {
    try {
      const saved = JSON.parse(fs.readFileSync(STORE_PATH, 'utf8'));
      if (Array.isArray(saved.rows) && saved.rows.length > 0) {
        const hasAttendanceFields = Object.prototype.hasOwnProperty.call(
          saved.rows[0],
          'classesConducted'
        );
        if (saved.meta?.source === 'seed' && !hasAttendanceFields) {
          return resetToSeed();
        }
        const hasEcapStudentId = Object.prototype.hasOwnProperty.call(
          saved.rows[0],
          'ecapStudentId'
        );
        if (!hasAttendanceFields || !hasEcapStudentId) {
          saved.rows = assignMissingEcapStudentIds(
            saved.rows.map((row) => ({
              ...row,
              asOn: row.asOn || DEFAULT_AS_ON,
              classesConducted: row.classesConducted ?? DEFAULT_CLASSES_CONDUCTED,
              classesAttended:
                row.classesAttended ?? computeDefaultAttended(row.rollNo, row.courseCode),
            }))
          );
          state = saved;
          persistState();
          return state;
        }
        state = saved;
        return state;
      }
    } catch (err) {
      console.warn('Could not read persisted store, falling back to seed data:', err.message);
    }
  }

  return resetToSeed();
}

function replaceFromBuffer(buffer, fileName) {
  const rows = parseBufferToRows(buffer);
  state = {
    rows,
    meta: {
      fileName: fileName || 'uploaded-master.xlsx',
      source: 'upload',
      updatedAt: new Date().toISOString(),
    },
  };
  persistState();
  return getStats();
}

function resetToSeed() {
  const seedRows = parseBufferToRows(Buffer.from(SEED_CSV, 'utf8'));
  state = {
    rows: seedRows,
    meta: {
      fileName: 'seed-data.csv',
      source: 'seed',
      updatedAt: new Date().toISOString(),
    },
  };
  persistState();
  return getStats();
}

function buildWorkbookBuffer(rows) {
  const orderedRows = rows.map((row) => {
    const out = {};
    for (const col of ALL_COLUMNS) {
      out[col] = row[col];
    }
    return out;
  });

  const worksheet = XLSX.utils.json_to_sheet(orderedRows, { header: ALL_COLUMNS });
  worksheet['!cols'] = [
    { wch: 12 }, // program
    { wch: 10 }, // branch
    { wch: 10 }, // semester
    { wch: 15 }, // ecapStudentId
    { wch: 15 }, // rollNo
    { wch: 34 }, // studentName
    { wch: 14 }, // courseCode
    { wch: 42 }, // courseName
    { wch: 14 }, // facultyEmpId
    { wch: 36 }, // facultyName
    { wch: 12 }, // asOn
    { wch: 18 }, // classesConducted
    { wch: 16 }, // classesAttended
  ];

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'MasterData');
  return XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
}

function buildTemplateBuffer() {
  const sampleRows = parseBufferToRows(Buffer.from(SEED_CSV, 'utf8')).slice(0, 4);
  return buildWorkbookBuffer(sampleRows);
}

function buildExportBuffer() {
  return buildWorkbookBuffer(state.rows);
}

function filterRows({ program, branch, semester, courseCode, facultyEmpId, ecapStudentId }) {
  const progFilter = normalizeFilter(program);
  const branchFilter = normalizeFilter(branch);
  const semFilter = normalizeFilter(semester);
  const courseFilter = normalizeFilter(courseCode);
  const facultyFilter = normalizeFilter(facultyEmpId);
  const studentFilter = normalizeFilter(ecapStudentId);

  return state.rows.filter(
    (row) =>
      matchesField(row.program, progFilter) &&
      matchesField(row.branch, branchFilter) &&
      matchesField(row.semester, semFilter) &&
      matchesField(row.courseCode, courseFilter) &&
      matchesField(row.facultyEmpId, facultyFilter) &&
      matchesField(row.ecapStudentId, studentFilter)
  );
}

function resolveCanonicalFilter(matchedRows, field, rawFilter, fallbackParser) {
  const normalized = normalizeFilter(rawFilter);
  if (normalized === null) return null;
  if (matchedRows.length > 0) {
    return matchedRows[0][field];
  }
  return fallbackParser ? fallbackParser(normalized) : normalized;
}

function getPrograms() {
  return {
    programs: uniqueSortedValues(state.rows.map((r) => r.program)),
  };
}

function getBranches(program) {
  const matched = filterRows({ program });
  return {
    program: resolveCanonicalFilter(matched, 'program', program),
    branches: uniqueSortedValues(matched.map((r) => r.branch)),
  };
}

function getActiveSemesters(program, branch) {
  const matched = filterRows({ program, branch });
  return {
    program: resolveCanonicalFilter(matched, 'program', program),
    branch: resolveCanonicalFilter(matched, 'branch', branch),
    activeSemesters: uniqueSortedValues(matched.map((r) => r.semester)),
  };
}

function getCourses(program, branch, semester) {
  const matched = filterRows({ program, branch, semester });
  const courseMap = new Map();

  for (const row of matched) {
    const key = `${row.courseCode.toLowerCase()}::${row.courseName.toLowerCase()}`;
    if (!courseMap.has(key)) {
      courseMap.set(key, {
        courseCode: row.courseCode,
        courseName: row.courseName,
      });
    }
  }

  const courses = Array.from(courseMap.values()).sort((a, b) =>
    a.courseCode.localeCompare(b.courseCode, undefined, { numeric: true, sensitivity: 'base' })
  );

  return {
    program: resolveCanonicalFilter(matched, 'program', program),
    branch: resolveCanonicalFilter(matched, 'branch', branch),
    semester: resolveCanonicalFilter(matched, 'semester', semester, parseSemester),
    courses,
  };
}

function getTimetableSelection(program, branch, semester, ecapStudentId) {
  const matched = filterRows({ program, branch, semester, ecapStudentId });
  const studentMap = new Map();

  for (const row of matched) {
    const studentKey = `${row.program.toLowerCase()}::${row.branch.toLowerCase()}::${String(row.semester).toLowerCase()}::${row.rollNo.toLowerCase()}`;
    if (!studentMap.has(studentKey)) {
      studentMap.set(studentKey, {
        ecapStudentId: row.ecapStudentId,
        rollNo: row.rollNo,
        studentName: row.studentName,
        courses: [],
        _courseKeys: new Set(),
      });
    }

    const student = studentMap.get(studentKey);
    const courseKey = `${row.courseCode.toLowerCase()}::${row.facultyEmpId.toLowerCase()}`;
    if (!student._courseKeys.has(courseKey)) {
      student._courseKeys.add(courseKey);
      student.courses.push({
        courseCode: row.courseCode,
        courseName: row.courseName,
        facultyEmpId: row.facultyEmpId,
        facultyName: row.facultyName,
      });
    }
  }

  const students = Array.from(studentMap.values())
    .map(({ _courseKeys, ...student }) => student)
    .sort((a, b) => a.rollNo.localeCompare(b.rollNo, undefined, { numeric: true, sensitivity: 'base' }));

  return {
    program: resolveCanonicalFilter(matched, 'program', program),
    branch: resolveCanonicalFilter(matched, 'branch', branch),
    semester: resolveCanonicalFilter(matched, 'semester', semester, parseSemester),
    students,
  };
}

function resolveAttendanceField(matchedRows, field, rawFilter, fallbackParser) {
  const normalized = normalizeFilter(rawFilter);
  if (normalized !== null) {
    if (matchedRows.length > 0) {
      return matchedRows[0][field];
    }
    return fallbackParser ? fallbackParser(normalized) : normalized;
  }
  const distinct = uniqueSortedValues(matchedRows.map((r) => r[field]));
  return distinct.length === 1 ? distinct[0] : null;
}

function getAttendance(program, branch, semester, courseCode, facultyEmpId, ecapStudentId) {
  const matched = filterRows({ program, branch, semester, courseCode, facultyEmpId, ecapStudentId });
  const asOn = matched.length > 0 ? matched[0].asOn || DEFAULT_AS_ON : null;
  const classesConducted =
    matched.length > 0 ? Number(matched[0].classesConducted ?? 0) : 0;

  const studentMap = new Map();
  for (const row of matched) {
    const key = row.rollNo.toLowerCase();
    if (!studentMap.has(key)) {
      const conducted = Number(row.classesConducted ?? classesConducted);
      const attended = Number(row.classesAttended ?? 0);
      const percentage =
        conducted > 0 ? Number(((attended / conducted) * 100).toFixed(2)) : 0;

      studentMap.set(key, {
        ecapStudentId: row.ecapStudentId,
        rollNo: row.rollNo,
        classesAttended: attended,
        percentage,
      });
    }
  }

  const students = Array.from(studentMap.values()).sort((a, b) =>
    a.rollNo.localeCompare(b.rollNo, undefined, { numeric: true, sensitivity: 'base' })
  );

  return {
    program: resolveAttendanceField(matched, 'program', program),
    branch: resolveAttendanceField(matched, 'branch', branch),
    semester: resolveAttendanceField(matched, 'semester', semester, parseSemester),
    courseCode: resolveAttendanceField(matched, 'courseCode', courseCode),
    facultyEmpId: resolveAttendanceField(matched, 'facultyEmpId', facultyEmpId),
    asOn,
    classesConducted,
    students,
  };
}

function getStats() {
  const programs = uniqueSortedValues(state.rows.map((r) => r.program));
  const branches = uniqueSortedValues(state.rows.map((r) => r.branch));
  const semesters = uniqueSortedValues(state.rows.map((r) => r.semester));
  const students = new Set(state.rows.map((r) => r.rollNo.toLowerCase()));
  const courses = new Set(state.rows.map((r) => r.courseCode.toLowerCase()));

  return {
    totalRows: state.rows.length,
    programs,
    branches,
    semesters,
    studentsCount: students.size,
    coursesCount: courses.size,
    fileName: state.meta.fileName,
    source: state.meta.source,
    updatedAt: state.meta.updatedAt,
    requiredColumns: ALL_COLUMNS,
  };
}

module.exports = {
  REQUIRED_COLUMNS,
  OPTIONAL_COLUMNS,
  ALL_COLUMNS,
  initStore,
  replaceFromBuffer,
  resetToSeed,
  buildTemplateBuffer,
  buildExportBuffer,
  getPrograms,
  getBranches,
  getActiveSemesters,
  getCourses,
  getTimetableSelection,
  getAttendance,
  getStats,
};
