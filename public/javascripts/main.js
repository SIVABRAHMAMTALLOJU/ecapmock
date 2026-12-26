const statRows = document.getElementById('statRows');
const statPrograms = document.getElementById('statPrograms');
const statBranches = document.getElementById('statBranches');
const statCourses = document.getElementById('statCourses');
const statStudents = document.getElementById('statStudents');
const statusMeta = document.getElementById('statusMeta');
const lanUrlsEl = document.getElementById('lanUrls');
const columnsListEl = document.getElementById('columnsList');

const fileInput = document.getElementById('fileInput');
const fileLabel = document.getElementById('fileLabel');
const dropzone = document.getElementById('dropzone');
const uploadForm = document.getElementById('uploadForm');
const uploadBtn = document.getElementById('uploadBtn');
const uploadAlert = document.getElementById('uploadAlert');
const resetSeedBtn = document.getElementById('resetSeedBtn');

const filterProgram = document.getElementById('filterProgram');
const filterBranch = document.getElementById('filterBranch');
const filterSemester = document.getElementById('filterSemester');
const filterCourseCode = document.getElementById('filterCourseCode');
const filterFacultyEmpId = document.getElementById('filterFacultyEmpId');
const filterEcapStudentId = document.getElementById('filterEcapStudentId');
const responseUrlEl = document.getElementById('responseUrl');
const responseStatusEl = document.getElementById('responseStatus');
const responseBodyEl = document.getElementById('responseBody');

function showAlert(message, type) {
  uploadAlert.textContent = message;
  uploadAlert.className = `alert ${type}`;
}

function renderStatus(data) {
  statRows.textContent = data.totalRows ?? 0;
  statPrograms.textContent = (data.programs || []).length;
  statBranches.textContent = (data.branches || []).length;
  statCourses.textContent = data.coursesCount ?? 0;
  statStudents.textContent = data.studentsCount ?? 0;

  const updated = data.updatedAt ? new Date(data.updatedAt).toLocaleString() : '-';
  statusMeta.textContent = `Active dataset: ${data.fileName} (${data.source}) • Programs: ${(data.programs || []).join(', ') || 'none'} • Branches: ${(data.branches || []).join(', ') || 'none'} • Updated: ${updated}`;

  const urls = [...(data.lanUrls || []), data.localUrl].filter(Boolean);
  lanUrlsEl.innerHTML = '';
  urls.forEach((url) => {
    const row = document.createElement('div');
    row.className = 'lan-url-row';

    const code = document.createElement('code');
    code.textContent = url;

    const copyBtn = document.createElement('button');
    copyBtn.type = 'button';
    copyBtn.className = 'btn btn-small';
    copyBtn.textContent = 'Copy';
    copyBtn.addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(url);
        copyBtn.textContent = 'Copied';
        setTimeout(() => {
          copyBtn.textContent = 'Copy';
        }, 1200);
      } catch {
        copyBtn.textContent = 'Copy failed';
      }
    });

    row.appendChild(code);
    row.appendChild(copyBtn);
    lanUrlsEl.appendChild(row);
  });

  if (Array.isArray(data.requiredColumns)) {
    columnsListEl.innerHTML = '';
    data.requiredColumns.forEach((col) => {
      const pill = document.createElement('span');
      pill.className = 'col-pill';
      pill.textContent = col;
      columnsListEl.appendChild(pill);
    });
  }
}

async function fetchStatus() {
  try {
    const res = await fetch('/api/status');
    const data = await res.json();
    renderStatus(data);
  } catch (err) {
    statusMeta.textContent = `Failed to load status: ${err.message}`;
  }
}

fileInput.addEventListener('change', () => {
  const file = fileInput.files[0];
  fileLabel.textContent = file
    ? `Selected: ${file.name} (${Math.ceil(file.size / 1024)} KB)`
    : 'Click to choose an Excel/CSV file, or drag & drop here';
});

dropzone.addEventListener('dragover', (e) => {
  e.preventDefault();
  dropzone.classList.add('dragover');
});

dropzone.addEventListener('dragleave', () => {
  dropzone.classList.remove('dragover');
});

dropzone.addEventListener('drop', (e) => {
  e.preventDefault();
  dropzone.classList.remove('dragover');
  if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
    fileInput.files = e.dataTransfer.files;
    fileInput.dispatchEvent(new Event('change'));
  }
});

uploadForm.addEventListener('submit', async (e) => {
  e.preventDefault();
  const file = fileInput.files[0];
  if (!file) {
    showAlert('Please choose an Excel (.xlsx/.xls) or CSV file first.', 'error');
    return;
  }

  const formData = new FormData();
  formData.append('file', file);
  uploadBtn.disabled = true;
  uploadBtn.textContent = 'Uploading...';

  try {
    const res = await fetch('/api/upload', {
      method: 'POST',
      body: formData,
    });
    const data = await res.json();
    if (!res.ok) {
      showAlert(data.error || 'Upload failed.', 'error');
    } else {
      showAlert(data.message || 'Uploaded successfully.', 'success');
      await fetchStatus();
    }
  } catch (err) {
    showAlert(`Upload error: ${err.message}`, 'error');
  } finally {
    uploadBtn.disabled = false;
    uploadBtn.textContent = 'Upload & Update APIs';
  }
});

resetSeedBtn.addEventListener('click', async () => {
  resetSeedBtn.disabled = true;
  try {
    const res = await fetch('/api/reset-seed', { method: 'POST' });
    const data = await res.json();
    showAlert(data.message || 'Reset to seed data.', 'success');
    await fetchStatus();
  } catch (err) {
    showAlert(`Reset failed: ${err.message}`, 'error');
  } finally {
    resetSeedBtn.disabled = false;
  }
});

function buildEndpointUrl(endpoint) {
  const params = new URLSearchParams();
  const program = filterProgram.value.trim();
  const branch = filterBranch.value.trim();
  const semester = filterSemester.value.trim();
  const courseCode = filterCourseCode.value.trim();
  const facultyEmpId = filterFacultyEmpId.value.trim();
  const ecapStudentId = filterEcapStudentId.value.trim();

  if (endpoint === 'programs') {
    return '/programs';
  }
  if (endpoint === 'branches') {
    if (program) params.set('program', program);
    const qs = params.toString();
    return qs ? `/branches?${qs}` : '/branches';
  }
  if (endpoint === 'active-semesters') {
    if (program) params.set('program', program);
    if (branch) params.set('branch', branch);
    const qs = params.toString();
    return qs ? `/active-semesters?${qs}` : '/active-semesters';
  }
  if (endpoint === 'courses') {
    if (program) params.set('program', program);
    if (branch) params.set('branch', branch);
    if (semester) params.set('semester', semester);
    const qs = params.toString();
    return qs ? `/courses?${qs}` : '/courses';
  }
  if (endpoint === 'timetableselection') {
    if (program) params.set('program', program);
    if (branch) params.set('branch', branch);
    if (semester) params.set('semester', semester);
    if (ecapStudentId) params.set('ecapStudentId', ecapStudentId);
    const qs = params.toString();
    return qs ? `/timetableselection?${qs}` : '/timetableselection';
  }
  if (endpoint === 'attendance') {
    if (program) params.set('program', program);
    if (branch) params.set('branch', branch);
    if (semester) params.set('semester', semester);
    if (courseCode) params.set('courseCode', courseCode);
    if (facultyEmpId) params.set('facultyEmpId', facultyEmpId);
    if (ecapStudentId) params.set('ecapStudentId', ecapStudentId);
    const qs = params.toString();
    return qs ? `/attendance?${qs}` : '/attendance';
  }
  return '/';
}

document.querySelectorAll('.test-btn').forEach((btn) => {
  btn.addEventListener('click', async () => {
    const url = buildEndpointUrl(btn.dataset.endpoint);
    responseUrlEl.textContent = `GET ${url}`;
    responseStatusEl.classList.remove('hidden', 'error');
    responseStatusEl.textContent = 'Loading...';

    try {
      const res = await fetch(url);
      const data = await res.json();
      responseStatusEl.textContent = `${res.status} ${res.statusText}`;
      if (!res.ok) responseStatusEl.classList.add('error');
      responseBodyEl.textContent = JSON.stringify(data, null, 2);
    } catch (err) {
      responseStatusEl.textContent = 'Error';
      responseStatusEl.classList.add('error');
      responseBodyEl.textContent = err.message;
    }
  });
});

fetchStatus();
