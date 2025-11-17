const API_BASE = "https://desktop-backend.onrender.com";

document.getElementById("downloadExcel").addEventListener("click", async () => {
  try {
    const originalText = document.getElementById("downloadExcel").textContent;
    document.getElementById("downloadExcel").textContent = "Generating Excel...";
    document.getElementById("downloadExcel").disabled = true;

    // Fetch enrolled and temporary enrolled students
    const response = await authFetch(`${API_BASE}/api/export/student-data`);
    
    if (!response.ok) {
      throw new Error(`HTTP error! status: ${response.status}`);
    }
    
    const data = await response.json();

    if (!data || data.length === 0) {
      alert("No enrolled students found to export");
      return;
    }

    const wb = XLSX.utils.book_new();

    // Format date function
    const formatDate = (dateString) => {
      if (!dateString) return '';
      
      try {
        const date = new Date(dateString);
        if (isNaN(date.getTime())) return dateString;
        
        // Format as YYYY-MM-DD
        const year = date.getFullYear();
        const month = String(date.getMonth() + 1).padStart(2, '0');
        const day = String(date.getDate()).padStart(2, '0');
        
        return `${year}-${month}-${day}`;
      } catch (error) {
        console.error('Error formatting date:', error);
        return dateString;
      }
    };

    // Create data array with your specific field order and formatted dates
    const excelData = data.map(student => [
      student.LRN || '',
      student.firstname || '',
      student.lastname || '',
      student.middlename || '',
      student.suffix || '',
      student.age || '',
      student.sex || '',
      student.status || '',
      student.nationality || '',
      formatDate(student.birthdate), // Format the birthdate
      student.birth_province || '',
      student.birth_municipality || '',
      student.religion || '',
      student.cpnumber || '',
      student.home_add || '',
      student.email || '',
      student.yearlevel || '',    
      student.semester || '',
      student.school_year || '',
      student.enrollment_status || '',
      student.strand || '',
      student.student_type || '',
      student.ip_community || '',
      student.ip_specify || '',
      student.fourps_beneficiary || '',
      student.fourps_id || '',
      student.FathersName || '',
      student.FathersContact || '',
      student.MothersName || '',
      student.MothersContact || '',
      student.GuardianName || '',
      student.GuardianContact || ''
    ]);

    // Add header row
    const headers = [
      'LRN',
      'First Name',
      'Last Name',
      'Middle Name',
      'Suffix',
      'Age',
      'Gender',
      'Civil Status',
      'Nationality',
      'Birth Date',
      'Birth Province',
      'Birth Municipality',
      'Religion',
      'Contact Number',
      'Home Address',
      'Email',
      'Year Level',
      'Semester',
      'School Year',
      'Enrollment Status',
      'Strand',
      'Student Type',
      'IP Community',
      'IP Specify',
      '4Ps Beneficiary',
      '4Ps ID',
      'Father\'s Name',
      'Father\'s Contact',
      'Mother\'s Name',
      'Mother\'s Contact',
      'Guardian\'s Name',
      'Guardian\'s Contact'
    ];

    // Combine headers and data
    const allData = [headers, ...excelData];

    const ws = XLSX.utils.aoa_to_sheet(allData);

    // Set column widths
    const colWidths = [
      { wch: 12 }, // LRN
      { wch: 15 }, // First Name
      { wch: 15 }, // Last Name
      { wch: 15 }, // Middle Name
      { wch: 8 },  // Suffix
      { wch: 5 },  // Age
      { wch: 8 },  // Gender
      { wch: 12 }, // Civil Status
      { wch: 12 }, // Nationality
      { wch: 12 }, // Birth Date
      { wch: 15 }, // Birth Province
      { wch: 18 }, // Birth Municipality
      { wch: 12 }, // Religion
      { wch: 15 }, // Contact Number
      { wch: 25 }, // Home Address
      { wch: 20 }, // Email
      { wch: 12 }, // Year Level
      { wch: 10 }, // Semester
      { wch: 12 }, // School Year
      { wch: 18 }, // Enrollment Status
      { wch: 20 }, // Strand
      { wch: 15 }, // Student Type
      { wch: 15 }, // IP Community
      { wch: 15 }, // IP Specify
      { wch: 15 }, // 4Ps Beneficiary
      { wch: 12 }, // 4Ps ID
      { wch: 20 }, // Father's Name
      { wch: 15 }, // Father's Contact
      { wch: 20 }, // Mother's Name
      { wch: 15 }, // Mother's Contact
      { wch: 20 }, // Guardian's Name
      { wch: 15 }  // Guardian's Contact
    ];
    
    ws['!cols'] = colWidths;

    // Style the header row
    if (allData.length > 0) {
      const range = XLSX.utils.decode_range(ws['!ref']);
      for (let C = range.s.c; C <= range.e.c; ++C) {
        const cellAddress = XLSX.utils.encode_cell({ r: 0, c: C });
        if (ws[cellAddress]) {
          ws[cellAddress].s = {
            font: { bold: true },
            fill: { fgColor: { rgb: "D3D3D3" } }
          };
        }
      }
    }

    XLSX.utils.book_append_sheet(wb, ws, "Enrolled Students");

    // Add metadata
    wb.Props = {
      Title: "Enrolled Students Export",
      Subject: "Complete enrolled and temporary enrolled student information",
      Author: "School Management System",
      CreatedDate: new Date()
    };

    const timestamp = new Date().toISOString().slice(0, 10);
    const filename = `enrolled_students_${timestamp}.xlsx`;
    
    XLSX.writeFile(wb, filename);

  } catch (error) {
    console.error("Excel export error:", error);
    alert("Error generating Excel file: " + error.message);
  } finally {
    document.getElementById("downloadExcel").textContent = "Download Excel";
    document.getElementById("downloadExcel").disabled = false;
  }
});

// ============================
// Role Management System
// ============================
let currentUserRole = 'super_admin'; // This will be set from JWT

const ROLE_PERMISSIONS = {
  super_admin: ['all'],
  registrar: [
    'dashboard', 'students', 'evaluation', 'new-enrollees', 
    'continuing-students', 'documents'
  ],
  admissions: [
    'dashboard', 'students', 'evaluation', 'new-enrollees'
  ]
};

// Function to extract role from JWT
function getUserRoleFromToken() {
  const token = getToken();
  if (!token) return null;
  
  try {
    const payload = JSON.parse(atob(token.split('.')[1]));
    return payload.role || 'super_admin';
  } catch (error) {
    console.error('Error decoding token:', error);
    return 'super_admin';
  }
}

// Function to check if user can access page
function canAccessPage(page) {
  if (currentUserRole === 'super_admin') return true;
  return ROLE_PERMISSIONS[currentUserRole]?.includes(page) || false;
}

// Role-based UI initialization
function initializeRoleBasedUI() {
  filterSidebarByRole();
  updateUIForRole();
  updateQuickActionsForRole();
  hideUnauthorizedButtons();
}

// Filter sidebar based on role
function filterSidebarByRole() {
  const navLinks = document.querySelectorAll('.nav-link[data-page]');
  
  navLinks.forEach(link => {
    const page = link.dataset.page;
    if (!canAccessPage(page)) {
      link.style.display = 'none';
    }
  });
  
  // Hide empty menu sections
  hideEmptyMenuSections();
}

// Hide menu labels with no visible links
function hideEmptyMenuSections() {
  const menuLabels = document.querySelectorAll('.menu-label');
  
  menuLabels.forEach(label => {
    const sectionLinks = [];
    let nextElement = label.nextElementSibling;
    
    // Collect all links in this section
    while (nextElement && nextElement.classList.contains('nav-link')) {
      sectionLinks.push(nextElement);
      nextElement = nextElement.nextElementSibling;
    }
    
    // Check if all links are hidden
    const allHidden = sectionLinks.every(link => link.style.display === 'none');
    if (allHidden) {
      label.style.display = 'none';
    }
  });
}

// Update UI based on role
function updateUIForRole() {
  // Update welcome message
  const headerText = document.querySelector('header p');
  if (headerText) {
    const roleName = currentUserRole.replace('_', ' ').toUpperCase();
    headerText.textContent = `Welcome Back, ${roleName}!`;
  }
}

// Hide buttons user shouldn't see
function hideUnauthorizedButtons() {
  // Hide settings for non-super-admins
  if (currentUserRole !== 'super_admin') {
    const settingsBtn = document.querySelector('[data-page="settings"]');
    if (settingsBtn) settingsBtn.style.display = 'none';
  }
  
  // Hide instructor/strand management for non-super-admins
  if (currentUserRole !== 'super_admin') {
    const instructorBtn = document.querySelector('[data-page="instructor"]');
    const strandsBtn = document.querySelector('[data-page="strands"]');
    if (instructorBtn) instructorBtn.style.display = 'none';
    if (strandsBtn) strandsBtn.style.display = 'none';
  }
  
  // Hide documents for admissions
  if (currentUserRole === 'admissions') {
    const documentsBtn = document.querySelector('[data-page="documents"]');
    const secondSemBtn = document.querySelector('[data-page="continuing-students"]');
    const announcementBtn = document.querySelector('[data-page="announcement"]');
    if (documentsBtn) documentsBtn.style.display = 'none';
    if (secondSemBtn) secondSemBtn.style.display = 'none';
    if (announcementBtn) announcementBtn.style.display = 'none';
  }
}

// Update quick actions based on role
function updateQuickActionsForRole() {
  const quickActionBtns = document.querySelectorAll('.quick-actions button');
  
  quickActionBtns.forEach(btn => {
    const page = btn.dataset.page;
    if (page && !canAccessPage(page)) {
      btn.style.display = 'none';
    }
  });
}

function getToken() {
  return localStorage.getItem("token");
}

function handleAuthFailure() {
  localStorage.removeItem("token");
  localStorage.removeItem("admin");
  alert("Session expired or unauthorized. Please log in again.");
  window.location.href = "../index.html";
}

async function authFetch(url, options = {}) {
  const token = getToken();
  if (!token) {
    handleAuthFailure();
    return Promise.reject(new Error("No token"));
  }

  // Build headers but avoid forcing Content-Type on FormData
  const headers = {
    ...(options.headers || {}),
    Authorization: `Bearer ${token}`,
  };

  // Only set JSON content type if body is NOT FormData and not explicitly set
  if (options.body && !(options.body instanceof FormData) && !headers["Content-Type"]) {
    headers["Content-Type"] = "application/json";
  }

  const res = await fetch(url.startsWith("http") ? url : `${API_BASE}${url}`, {
    ...options,
    headers,
  }).catch((err) => {
    console.error("Network error:", err);
    throw err;
  });

  if (res.status === 401 || res.status === 403) {
    handleAuthFailure();
    return Promise.reject(new Error("Unauthorized"));
  }

  return res;
}

// ============================
// Sidebar Toggle
// ============================
const sidebar = document.getElementById("sidebar");
const toggleSidebar = document.getElementById("toggleSidebar");
const logoText = document.querySelector(".logo-text");
const navTexts = document.querySelectorAll(".nav-link span");
const navLinks = document.querySelectorAll(".nav-link");

if (toggleSidebar) {
  toggleSidebar.addEventListener("click", () => {
    sidebar.classList.toggle("collapsed");
    logoText.classList.toggle("hide");
    navTexts.forEach((span) => span.classList.toggle("hide"));
  });
}

// ============================
// Page Navigation
// ============================
navLinks.forEach((link) => {
    link.addEventListener("click", (e) => {
        e.preventDefault();
        const pageId = link.getAttribute("data-page");
        if (pageId) switchPage(pageId);
        
        // Load specific data when pages are clicked
        if (pageId === 'settings') {
            loadEnrollmentSettings();
            checkAndUpdateEnrollmentStatus();
        } else if (pageId === 'continuing-students') {
            loadContinuingStudents();
        }
    });
});

// Update the page navigation to initialize document search
function switchPage(pageId) {
  // Check if user has access to this page
  if (!canAccessPage(pageId)) {
    alert('Access denied - You do not have permission to view this page');
    return;
  }
  
  document.querySelectorAll(".page").forEach((page) => (page.style.display = "none"));
  const newPage = document.getElementById(pageId);
  if (newPage) newPage.style.display = "block";
  navLinks.forEach((link) => link.classList.toggle("active", link.getAttribute("data-page") === pageId));
  
  // Initialize document search when documents page is opened
  if (pageId === 'documents') {
    setupDocumentSearch();
  }
}

// ============================
// Dashboard Charts & Stats
// ============================
let lastDashboardData = null;
let enrollmentChart, strandChart;

async function loadDashboardData() {
  try {
    const res = await authFetch(`${API_BASE}/api/dashboard/stats`);
    if (!res.ok) throw new Error(`HTTP error! status: ${res.status}`);
    const data = await res.json();

    // prevent unnecessary rerender
    if (JSON.stringify(data) === JSON.stringify(lastDashboardData)) return;
    lastDashboardData = data;

    document.getElementById("enrolledCount").textContent = data.enrolled || 0;
    document.getElementById("rejectedCount").textContent = data.rejected || 0;
    document.getElementById("underReviewCount").textContent = data.under_review || 0;
    document.getElementById("newEnrolleeCount").textContent = data.pending || 0;

    const trendMonths = (data.trend || []).map((item) => item.month);
    const trendCounts = (data.trend || []).map((item) => parseInt(item.count, 10) || 0);

    const ctx1 = document.getElementById("enrollmentChart")?.getContext("2d");
    if (ctx1) {
      if (enrollmentChart) enrollmentChart.destroy();
      enrollmentChart = new Chart(ctx1, {
        type: "line",
        data: {
          labels: trendMonths,
          datasets: [
            {
              label: "Enrollees",
              data: trendCounts,
              borderColor: "#3498db",
              backgroundColor: "rgba(52,152,219,0.2)",
              tension: 0.4,
              fill: true,
            },
          ],
        },
        options: { responsive: true, plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true } } },
      });
    }

    const strandLabels = (data.strand || []).map((s) => s.strand);
    const strandCounts = (data.strand || []).map((s) => parseInt(s.count, 10) || 0);

    const ctx2 = document.getElementById("strandChart")?.getContext("2d");
    if (ctx2) {
      if (strandChart) strandChart.destroy();
      strandChart = new Chart(ctx2, {
        type: "doughnut",
        data: {
          labels: strandLabels,
          datasets: [{ data: strandCounts, backgroundColor: ["#3498db", "#27ae60", "#e67e22", "#9b59b6", "#f1c40f", "#1abc9c"] }],
        },
        options: { responsive: true, plugins: { legend: { position: "bottom" } } },
      });
    }
  } catch (err) {
    console.error("Dashboard data error:", err);
  }
}

// ============================
// Student List Management
// ============================
let allStudents = [];

async function fetchStudentList() {
  try {
    const res = await authFetch(`${API_BASE}/api/enrollees/students`);
    if (!res.ok) throw new Error(`HTTP error! status: ${res.status}`);
    allStudents = await res.json();
    renderStudentList();
  } catch (err) {
    console.error("Error fetching students:", err);
    const studentList = document.getElementById("studentList");
    if (studentList) studentList.innerHTML = `<tr><td colspan="6">Error loading students.</td></tr>`;
  }
}

function renderStudentList() {
  const searchTerm = document.getElementById("searchStudents").value.toLowerCase();
  const studentList = document.getElementById("studentList");
  
  if (!studentList) return;

  // Filter students to show only enrolled and temporary enrolled
  const filteredData = allStudents.filter(student => {
    const fullName = (student.firstname + " " + student.lastname).toLowerCase();
    const matchesSearch = 
      fullName.includes(searchTerm) ||
      (student.LRN && student.LRN.toLowerCase().includes(searchTerm)) ||
      (student.strand && student.strand.toLowerCase().includes(searchTerm)) ||
      (student.student_type && student.student_type.toLowerCase().includes(searchTerm));
    
    const isEnrolledOrTemporary = 
      student.enrollment_status === "Enrolled" || 
      student.enrollment_status === "Temporary Enrolled";
    
    return matchesSearch && isEnrolledOrTemporary;
  });

  studentList.innerHTML = "";

  if (filteredData.length === 0) {
    studentList.innerHTML = `<tr><td colspan="7">No enrolled students found.</td></tr>`;
    return;
  }

  filteredData.forEach((student, index) => {
    const statusClass = student.enrollment_status === "Enrolled" ? "status-enrolled" : "status-temporary";
    
    studentList.innerHTML += `
      <tr>
        <td>${index + 1}</td>
        <td>${student.LRN || "N/A"}</td>
        <td>${student.firstname || ""} ${student.lastname || ""} ${student.suffix || ''}</td>
        <td>${student.strand || "N/A"}</td>
        <td>${student.yearlevel || "N/A"}</td>
        <td>${student.semester || "N/A"}</td>
        <td><span class="${statusClass}">${student.enrollment_status || "N/A"}</span></td>
      </tr>
    `;
  });
}

// Add search functionality
document.getElementById("searchStudents")?.addEventListener("input", renderStudentList);

// ============================
// Enrollee Management
// ============================
const addEnrolleeBtn = document.getElementById("addEnrolleeBtn");
const enrolleeModal = document.getElementById("enrolleeModal");
const closeEnrolleeModal = document.getElementById("closeEnrolleeModal");
const cancelEnrolleeBtn = document.getElementById("cancelEnrolleeBtn");
const enrolleeForm = document.getElementById("enrolleeForm");
let allEnrollees = [];

async function fetchNewEnrollees() {
  try {
    const res = await authFetch(`${API_BASE}/api/enrollees`);
    if (!res.ok) throw new Error(`HTTP error! status: ${res.status}`);
    allEnrollees = await res.json();
    renderEnrollees();
  } catch (err) {
    console.error("Error fetching enrollees:", err);
    const enrolleesBody = document.getElementById("enrolleesBody");
    if (enrolleesBody) enrolleesBody.innerHTML = `<tr><td colspan="11">Error loading data.</td></tr>`;
  }
}

function renderEnrollees() {
  const searchTerm = document.getElementById("searchEnrollees").value.toLowerCase();
  const entriesCount = parseInt(document.getElementById("entriesCount").value, 10);

  const filteredData = allEnrollees.filter(student => {
    const fullName = (student.firstname + " " + student.lastname).toLowerCase();
    return (
      fullName.includes(searchTerm) ||
      (student.LRN && student.LRN.toLowerCase().includes(searchTerm)) ||
      (student.strand && student.strand.toLowerCase().includes(searchTerm)) ||
      (student.student_type && student.student_type.toLowerCase().includes(searchTerm))
    );
  });

  const tbody = document.getElementById("enrolleesBody");
  tbody.innerHTML = "";

  if (filteredData.length === 0) {
    tbody.innerHTML = `<tr><td colspan="11">No matching enrollees found.</td></tr>`;
    return;
  }

  filteredData.slice(0, entriesCount).forEach((student) => {
    let documentsHTML = "";

    if (student.student_type === "New Enrollee") {
      documentsHTML = `
        Birth Cert: ${student.birth_cert ? "✅" : "❌"}<br>
        Form 137: ${student.form137 ? "✅" : "❌"}<br>
        Good Moral: ${student.good_moral ? "✅" : "❌"}<br>
        Report Card: ${student.report_card ? "✅" : "❌"}<br>
        2x2 Picture: ${student.picture ? "✅" : "❌"}
      `;
    } else if (student.student_type === "Transferee") {
      documentsHTML = `   
        Birth Cert: ${student.birth_cert ? "✅" : "❌"}<br>
        Form 137: ${student.form137 ? "✅" : "❌"}<br>
        Good Moral: ${student.good_moral ? "✅" : "❌"}<br>
        Report Card: ${student.report_card ? "✅" : "❌"}<br>
        Transcript Record: ${student.transcript_records ? "✅" : "❌"}<br>
        Honorable Dismissal: ${student.honorable_dismissal ? "✅" : "❌"}<br>
        2x2 Picture: ${student.picture ? "✅" : "❌"}
      `;
    } else {
      documentsHTML = "❌ No Documents";
    }

    tbody.innerHTML += `
      <tr>
        <td>${student.LRN}</td>
        <td>${student.firstname} ${student.lastname}</td>
        <td>${student.sex}</td>
        <td>${student.age}</td>
        <td>${student.home_add}</td>
        <td>${student.cpnumber}</td>
        <td>${student.student_type}</td>
        <td>${student.enrollment_status}</td>
        <td>${student.strand}</td>
        <td class="doc-status">${documentsHTML}</td>
        <td>
          <button class="review-btn" data-id="${student.LRN}">Confirm</button>
          <button class="delete-btn" id="delete-enrollee" data-id="${student.LRN}">Delete</button>
        </td>
      </tr>
    `;
  });
  attachEnrolleeActionListeners();
}

document.getElementById("searchEnrollees").addEventListener("input", renderEnrollees);
document.getElementById("entriesCount").addEventListener("change", renderEnrollees);

// Modal listeners for adding a new enrollee
if (addEnrolleeBtn) {
  addEnrolleeBtn.addEventListener("click", () => {
    enrolleeForm.reset();
    document.getElementById("enrolleeModalTitle").textContent = "Add New Enrollee";
    enrolleeModal.classList.add("show");
  });
}
if (closeEnrolleeModal) closeEnrolleeModal.addEventListener("click", () => enrolleeModal.classList.remove("show"));
if (cancelEnrolleeBtn) cancelEnrolleeBtn.addEventListener("click", () => enrolleeModal.classList.remove("show"));
window.addEventListener("click", (e) => {
  if (e.target === enrolleeModal) enrolleeModal.classList.remove("show");
});

// Form submission for adding a new enrollee
if (enrolleeForm) {
  enrolleeForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const formData = new FormData(enrolleeForm);
    const enrolleeData = Object.fromEntries(formData.entries());

    try {
      const res = await authFetch(`${API_BASE}/api/enrollees`, {
        method: "POST",
        body: JSON.stringify(enrolleeData),
      });
      const result = await res.json();
      if (!res.ok) throw new Error(result.message || `Failed to add enrollee.`);

      alert("✅ New enrollee added successfully!");
      enrolleeModal.classList.remove("show");
      fetchNewEnrollees(); // Refresh the table
      loadDashboardData(); // Refresh dashboard stats
    } catch (err) {
      console.error("Error adding enrollee:", err);
      alert(`❌ Error: ${err.message}`);
    }
  });
}

function attachEnrolleeActionListeners() {
  document.querySelectorAll(".review-btn").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const LRN = btn.dataset.id;
      if (!confirm("Mark this student as 'Under Review'?")) return;

      try {
        const res = await authFetch(`${API_BASE}/api/enrollees/update-status`, {
          method: "POST",
          body: JSON.stringify({ LRN, status: "Under Review" }),
        });
        const result = await res.json();
        if (res.ok) {
          alert(result.message);
          fetchNewEnrollees(); // Re-fetch to update the allEnrollees array
          fetchEvaluation();   // Re-fetch evaluation data as an enrollee moved there
          loadDashboardData(); // Update dashboard counts
        } else alert(result.message || "❌ Failed to update");
      } catch (err) {
        console.error("Error updating status:", err);
        alert("An error occurred.");
      }
    });
  });

  document.querySelectorAll("#delete-enrollee").forEach((btn) => {
    btn.addEventListener("click", async (event) => {

      const LRN = btn.dataset.id;
      if (!confirm("Delete this student?")) return;

      try {
        const res = await authFetch(`${API_BASE}/api/enrollees/delete-student`, {
          method: "POST",
          body: JSON.stringify({ LRN }),
        });

        const result = await res.json();

        if (res.ok) {
          alert(result.message);
          fetchNewEnrollees();
          fetchEvaluation();
          loadDashboardData();
        } else {
          alert(result.message || "❌ Failed to delete student");
        }
      } catch (err) {
        console.error("Error deleting student:", err);
        alert("An error occurred.");
      }
    });
  });
}

// ============================
// Evaluation Management
// ============================
let allEvaluationStudents = [];
async function fetchEvaluation() {
  try {
    const res = await authFetch(`${API_BASE}/api/enrollees/under-review`);
    if (!res.ok) throw new Error(`HTTP error! status: ${res.status}`);
    allEvaluationStudents = await res.json();
    renderEvaluation();
  } catch (err) {
    console.error("Error fetching evaluation:", err);
    const evaluationBody = document.getElementById("evaluationBody");
    if (evaluationBody) evaluationBody.innerHTML = `<tr><td colspan="7">Error loading data.</td></tr>`;
  }
}

// Update the renderEvaluation function
function renderEvaluation() {
  const searchTerm = document.getElementById("searchEvaluation").value.toLowerCase();
  const entriesCount = parseInt(document.getElementById("entriesEvaluation").value, 10);

  const filteredData = allEvaluationStudents.filter(student => {
    const fullName = (student.firstname + " " + student.lastname).toLowerCase();
    return (
      fullName.includes(searchTerm) ||
      (student.LRN && student.LRN.toLowerCase().includes(searchTerm)) ||
      (student.strand && student.strand.toLowerCase().includes(searchTerm)) ||
      (student.student_type && student.student_type.toLowerCase().includes(searchTerm))
    );
  });

  const tbody = document.getElementById("evaluationBody");
  tbody.innerHTML = "";

  if (filteredData.length === 0) {
    tbody.innerHTML = `<tr><td colspan="7">No matching students found.</td></tr>`;
    return;
  }

  filteredData.slice(0, entriesCount).forEach((student) => {
    const isTemporaryEnrolled = student.enrollment_status === "Temporary Enrolled";
    
    // Determine status class and text
    let statusClass = "status-under-review";
    let statusText = student.enrollment_status || "Pending";
    
    if (isTemporaryEnrolled) {
      statusClass = "status-temporary";
    } else if (student.enrollment_status === "Under Review") {
      statusClass = "status-under-review";
    }

    // Action buttons based on enrollment status
    let actionButtons = '';
    
    if (isTemporaryEnrolled) {
      // Only show Enroll and Reject buttons for Temporary Enrolled students
      actionButtons = `
        <button class="approve-btn" data-id="${student.LRN}">✅ Enroll</button>
        <button class="reject-btn" data-id="${student.LRN}" data-name="${student.lastname.toUpperCase()}, ${student.firstname}">Reject</button>
      `;
    } else {
      // Show all buttons for Under Review students
      actionButtons = `
        <button class="approve-btn" data-id="${student.LRN}">✅ Enrolled</button>
        <button class="temporary-btn" data-id="${student.LRN}" data-name="${student.lastname.toUpperCase()}, ${student.firstname}">✅ Temporary Enrolled</button>
        <button class="reject-btn" data-id="${student.LRN}" data-name="${student.lastname.toUpperCase()}, ${student.firstname}">Reject</button>
      `;
    }

    tbody.innerHTML += `
      <tr>
        <td>${student.LRN || "N/A"}</td>
        <td>${student.firstname || ""} ${student.lastname || ""} ${student.suffix || ''}</td>
        <td>${student.strand || "N/A"}</td>
        <td>${student.student_type || "N/A"}</td>
        <td><span class="${statusClass}">${statusText}</span></td>
        <td>
          <button class="view-details-btn" data-student='${JSON.stringify(student).replace(/'/g, "&#39;")}'>
            View Details
          </button>
        </td>
        <td>
          ${actionButtons}
        </td>
      </tr>
    `;
  });

  attachEvaluationActionListeners();
}

function openStudentDetailsModal(student) {
  const modal = document.getElementById('studentDetailsModal');
  const detailsContent = document.getElementById('studentDetailsContent');
  const documentButtons = document.getElementById('documentButtons');
  
  // Populate student details
  detailsContent.innerHTML = `
    <div class="detail-row">
      <div class="detail-label">LRN:</div>
      <div class="detail-value">${student.LRN || 'N/A'}</div>
    </div>
    <div class="detail-row">
      <div class="detail-label">Name:</div>
      <div class="detail-value">${student.firstname || ''} ${student.lastname || ''} ${student.suffix || ''}</div>
    </div>
    <div class="detail-row">
      <div class="detail-label">Strand:</div>
      <div class="detail-value">${student.strand || 'N/A'}</div>
    </div>
    <div class="detail-row">
      <div class="detail-label">Year Level:</div>
      <div class="detail-value">${student.yearlevel || 'N/A'}</div>
    </div>
    <div class="detail-row">
      <div class="detail-label">Student Type:</div>
      <div class="detail-value">${student.student_type || 'N/A'}</div>
    </div>
    <div class="detail-row">
      <div class="detail-label">Status:</div>
      <div class="detail-value">${student.enrollment_status || 'Pending'}</div>
    </div>
    <div class="detail-row">
      <div class="detail-label">Email:</div>
      <div class="detail-value">${student.email || 'N/A'}</div>
    </div>
    <div class="detail-row">
      <div class="detail-label">Contact:</div>
      <div class="detail-value">${student.cpnumber || 'N/A'}</div>
    </div>
    <div class="detail-row">
      <div class="detail-label">Address:</div>
      <div class="detail-value">${student.home_add || 'N/A'}</div>
    </div>
  `;
  
  // Create document buttons based on student type
  documentButtons.innerHTML = '';
  
  // First, load the current verification status
  loadDocumentVerificationStatus(student.LRN).then(verificationStatus => {
    if (student.student_type == "New Enrollee") {
      createDocumentButton('Birth Certificate', student.birth_cert, student, 'birth_cert', verificationStatus);
      createDocumentButton('Form 137', student.form137, student, 'form137', verificationStatus);
      createDocumentButton('Good Moral', student.good_moral, student, 'good_moral', verificationStatus);
      createDocumentButton('Report Card', student.report_card, student, 'report_card', verificationStatus);
      createDocumentButton('2x2 Picture', student.picture, student, 'picture', verificationStatus);
    } else if (student.student_type == "Transferee") {
      createDocumentButton('Birth Certificate', student.birth_cert, student, 'birth_cert', verificationStatus);
      createDocumentButton('Form 137', student.form137, student, 'form137', verificationStatus);
      createDocumentButton('Good Moral', student.good_moral, student, 'good_moral', verificationStatus);
      createDocumentButton('Report Card', student.report_card, student, 'report_card', verificationStatus);
      createDocumentButton('Transcript Records', student.transcript_records, student, 'transcript_records', verificationStatus);
      createDocumentButton('Honorable Dismissal', student.honorable_dismissal, student, 'honorable_dismissal', verificationStatus);
      createDocumentButton('2x2 Picture', student.picture, student, 'picture', verificationStatus);
    } else {
      documentButtons.innerHTML = '<p>No documents available for this student type.</p>';
    }
  });
  
  // Clear document preview
  document.getElementById('documentPreview').innerHTML = '<p>Select a document to preview</p>';
  
  // Show modal
  modal.style.display = 'flex';
}

async function loadDocumentVerificationStatus(LRN) {
  try {
    const response = await authFetch(`${API_BASE}/api/documents/verification-status/${LRN}`);
    if (response.ok) {
      const result = await response.json();
      // Return the verificationStatus object from the response
      return result.verificationStatus || {};
    } else {
      console.warn('Failed to load verification status, using default');
      return {};
    }
  } catch (error) {
    console.error('Error loading verification status:', error);
    return {};
  }
}


function createDocumentButton(label, documentUrl, student, documentType, verificationStatus = {}) {
  const documentButtons = document.getElementById('documentButtons');
  const buttonContainer = document.createElement('div');
  buttonContainer.className = 'document-button-container';
  
  // Check if this document is already verified
  const isVerified = verificationStatus[documentType] === true;
  
  // Add verified class to container for green styling
  if (isVerified) {
    buttonContainer.classList.add('verified');
  }
  
  // Left side: Check button and document name
  const leftSide = document.createElement('div');
  leftSide.className = 'document-left-side';
  
  // Check button - always shown
  const checkBtn = document.createElement('button');
  checkBtn.className = 'check-btn';
  checkBtn.innerHTML = '✓';
  
  if (isVerified) {
    checkBtn.classList.add('verified');
    checkBtn.style.backgroundColor = '#28a745';
    checkBtn.title = 'Document Verified Physically - Click to remove';
  } else {
    checkBtn.title = 'Mark as Document Verified Physically';
  }
  
  checkBtn.onclick = () => {
    verifyDocument(student.LRN, documentType, label, checkBtn, buttonContainer);
  };
  
  // Document name - always shown
  const docName = document.createElement('span');
  docName.className = 'document-name';
  docName.textContent = label;
  
  // Add verification badge if verified
  if (isVerified) {
    const verifiedBadge = document.createElement('span');
    verifiedBadge.className = 'verified-badge';
    verifiedBadge.textContent = ' (Verified)';
    verifiedBadge.style.color = '#28a745';
    verifiedBadge.style.fontSize = '12px';
    verifiedBadge.style.marginLeft = '5px';
    docName.appendChild(verifiedBadge);
  }
  
  leftSide.appendChild(checkBtn);
  leftSide.appendChild(docName);
  
  // Right side: View and Upload buttons - ONLY show if NOT verified
  const rightSide = document.createElement('div');
  rightSide.className = 'document-right-side';
  
  if (!isVerified) {
    if (documentUrl && documentUrl.trim() !== "") {
      // Document exists but not verified: Show View and Replace buttons
      const viewBtn = document.createElement('button');
      viewBtn.className = 'doc-btn';
      viewBtn.innerHTML = '👁️ View';
      viewBtn.onclick = () => {
        previewDocument(documentUrl);
        activateSplitView();
      };
      
      const uploadBtn = document.createElement('button');
      uploadBtn.className = 'upload-btn';
      uploadBtn.innerHTML = '📤 Replace';
      uploadBtn.onclick = () => {
        // Functionality to be added later
        console.log(`Upload replacement for ${label} for student ${student.LRN}`);
      };
      
      rightSide.appendChild(viewBtn);
      rightSide.appendChild(uploadBtn);
    } else {
      // Document missing and not verified: Show only Upload button with missing style
      const uploadBtn = document.createElement('button');
      uploadBtn.className = 'upload-btn missing';
      uploadBtn.innerHTML = '📤 Upload';
      uploadBtn.onclick = () => {
        // Functionality to be added later
        console.log(`Upload ${label} for student ${student.LRN}`);
      };
      
      rightSide.appendChild(uploadBtn);
      
      // Also style the document name to indicate it's missing
      docName.style.color = '#dc3545';
      docName.innerHTML = `${label} <span style="color: #dc3545; font-size: 12px;">(Missing)</span>`;
    }
  } else {
    // Document is verified - show clean verification status
    const verifiedStatus = document.createElement('span');
    verifiedStatus.className = 'verified-status';
    verifiedStatus.innerHTML = '✅ Verified';
    verifiedStatus.style.color = '#28a745';
    verifiedStatus.style.fontWeight = '600';
    verifiedStatus.style.fontSize = '13px';
    rightSide.appendChild(verifiedStatus);
  }
  
  // Assemble the container
  buttonContainer.appendChild(leftSide);
  buttonContainer.appendChild(rightSide);
  documentButtons.appendChild(buttonContainer);
  
  return buttonContainer;
}

async function verifyDocument(LRN, documentType, documentName, checkButton, buttonContainer) {
  if (!LRN || !documentType) {
    alert('Error: Missing student or document information');
    return;
  }

  // Check if already verified
  if (checkButton.classList.contains('verified')) {
    if (confirm(`Remove physical verification for ${documentName}?`)) {
      try {
        const response = await authFetch(`${API_BASE}/api/documents/unverify`, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
          },
          body: JSON.stringify({
            LRN: LRN,
            documentType: documentType
          })
        });

        const result = await response.json();
        
        if (response.ok) {
          // Remove verification UI completely
          buttonContainer.classList.remove('verified');
          checkButton.classList.remove('verified');
          checkButton.style.backgroundColor = '';
          checkButton.title = 'Mark as Document Verified Physically';
          
          // Remove verification badge from document name
          const docName = buttonContainer.querySelector('.document-name');
          const verifiedBadge = docName.querySelector('.verified-badge');
          if (verifiedBadge) {
            verifiedBadge.remove();
          }
          
          // Reset document name color if it was missing
          docName.style.color = '';
          docName.innerHTML = docName.textContent; // Remove any HTML
          
          // Show view/replace buttons again based on document availability
          const rightSide = buttonContainer.querySelector('.document-right-side');
          rightSide.innerHTML = '';
          
          // For now, show a simple refresh message
          const refreshMsg = document.createElement('span');
          refreshMsg.textContent = 'Refresh to see actions';
          refreshMsg.style.color = '#6c757d';
          refreshMsg.style.fontSize = '12px';
          rightSide.appendChild(refreshMsg);
          
          showNotification(`Physical verification removed for ${documentName}`, 'success');
        } else {
          throw new Error(result.message || 'Failed to remove verification');
        }
      } catch (error) {
        console.error('Error removing verification:', error);
        showNotification('Error removing verification', 'error');
      }
    }
    return;
  }

  // Verify the document
  if (!confirm(`Mark ${documentName} as DOCUMENT VERIFIED PHYSICALLY?\n\nThis confirms you have physically verified the original hard copy document.`)) {
    return;
  }

  try {
    const response = await authFetch(`${API_BASE}/api/documents/verify`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        LRN: LRN,
        documentType: documentType,
        verifiedBy: currentUserRole // or get actual user name from token
      })
    });

    const result = await response.json();
    
    if (response.ok) {
      // Update UI to show complete verification
      buttonContainer.classList.add('verified');
      checkButton.classList.add('verified');
      checkButton.style.backgroundColor = '#28a745';
      checkButton.title = 'Document Verified Physically - Click to remove';
      
      // Add verification badge
      const docName = buttonContainer.querySelector('.document-name');
      const verifiedBadge = document.createElement('span');
      verifiedBadge.className = 'verified-badge';
      verifiedBadge.textContent = ' (Verified)';
      verifiedBadge.style.color = '#28a745';
      verifiedBadge.style.fontSize = '12px';
      verifiedBadge.style.marginLeft = '5px';
      docName.appendChild(verifiedBadge);
      
      // Remove view/replace buttons and show verification status
      const rightSide = buttonContainer.querySelector('.document-right-side');
      rightSide.innerHTML = '';
      
      const verifiedStatus = document.createElement('span');
      verifiedStatus.className = 'verified-status';
      verifiedStatus.innerHTML = '✅ Verified';
      verifiedStatus.style.color = '#28a745';
      verifiedStatus.style.fontWeight = '600';
      verifiedStatus.style.fontSize = '13px';
      rightSide.appendChild(verifiedStatus);
      
      showNotification(`✅ ${documentName} marked as Document Verified Physically`, 'success');
    } else {
      throw new Error(result.message || 'Failed to verify document');
    }
  } catch (error) {
    console.error('Error verifying document:', error);
    showNotification('Error verifying document', 'error');
  }
}

function activateSplitView() {
  const modalContent = document.querySelector('#studentDetailsModal .modal-content');
  modalContent.classList.add('split-view');
}

function closeSplitView() {
  const modalContent = document.querySelector('#studentDetailsModal .modal-content');
  modalContent.classList.remove('split-view');
}

function previewDocument(documentUrl) {
  const preview = document.getElementById('documentPreview');
  preview.innerHTML = `
    <div style="width:100%;height:100%;display:flex;align-items:center;justify-content:center;">
      <img src="${documentUrl}" alt="Document Preview" 
           style="max-width:100%;max-height:100%;border-radius:8px;box-shadow:0 2px 10px rgba(0,0,0,0.1);"
           onerror="this.style.display='none'; this.parentElement.innerHTML='<p style=\\'color:red;\\'>Error loading document. The file may be corrupted or unavailable.</p>'">
    </div>
  `;
}

// Close modal handlers
document.getElementById('closeStudentDetailsModal').addEventListener('click', () => {
  document.getElementById('studentDetailsModal').style.display = 'none';
});

// Close preview button
document.addEventListener('click', (e) => {
  if (e.target.classList.contains('close-preview-btn')) {
    closeSplitView();
  }
});

// Close modal when clicking outside
window.addEventListener('click', (e) => {
  const modal = document.getElementById('studentDetailsModal');
  if (e.target == modal) {
    modal.style.display = 'none';
  }
});

// Update the attachEvaluationActionListeners to handle password logic based on current status
function attachEvaluationActionListeners() {
  // View Details buttons
  document.querySelectorAll('.view-details-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      const studentData = JSON.parse(btn.dataset.student.replace(/&#39;/g, "'"));
      openStudentDetailsModal(studentData);
    });
  });
  
// Fix the enrollment approval function in attachEvaluationActionListeners
document.querySelectorAll(".approve-btn").forEach((btn) => {
    btn.addEventListener("click", async () => {
        const LRN = btn.dataset.id;

        // Find the student's data to check current status
        const student = allEvaluationStudents.find(s => s.LRN === LRN);
        if (!student) {
            alert("Error: Could not find student data.");
            return;
        }

        const isTemporaryEnrolled = student.enrollment_status === "Temporary Enrolled";
        const statusText = isTemporaryEnrolled ? "Enroll" : "Enrolled";
        
        if (!confirm(`✅ Approve this enrollment as ${statusText}?`)) return;

        try {
            let requestBody = {
                LRN,
                status: "Enrolled"
            };

            // For Temporary Enrolled → Enrolled: Check if we need to send password
            if (isTemporaryEnrolled) {
                // Check if student already has an account with password
                try {
                    const accountCheck = await authFetch(`${API_BASE}/api/enrollees/check-account/${LRN}`);
                    if (accountCheck.ok) {
                        const accountData = await accountCheck.json();
                        if (accountData.hasPassword) {
                            // Student already has password, no need to send new one
                            console.log("Student already has password, proceeding without plainPassword");
                        } else {
                            // Student doesn't have password, generate one
                            const lastName = student.lastname.trim();
                            const lastFourOfLRN = student.LRN.slice(-4);
                            const plainTextPassword = `SV8B-${lastName}${lastFourOfLRN}`;
                            requestBody.plainPassword = plainTextPassword;
                        }
                    }
                } catch (accountError) {
                    console.log("Could not check account status, proceeding without password check");
                    // If we can't check, assume we need to send password
                    const lastName = student.lastname.trim();
                    const lastFourOfLRN = student.LRN.slice(-4);
                    const plainTextPassword = `SV8B-${lastName}${lastFourOfLRN}`;
                    requestBody.plainPassword = plainTextPassword;
                }
            } else {
                // Under Review → Enrolled: Always send password for new enrollment
                const lastName = student.lastname.trim();
                const lastFourOfLRN = student.LRN.slice(-4);
                const plainTextPassword = `SV8B-${lastName}${lastFourOfLRN}`;
                requestBody.plainPassword = plainTextPassword;
            }

            const response = await authFetch(`${API_BASE}/api/enrollees/update-status`, {
                method: "POST",
                body: JSON.stringify(requestBody),
            });

            const result = await response.json();
            
            if (response.ok) {
                // Check if the response includes password info
                if (result.password) {
                    alert(`${result.message}\n\n${result.password}`);
                } else {
                    alert(result.message);
                }
                
                fetchEvaluation();
                loadDashboardData();
                
                // If this was from continuing students page, reload that too
                if (document.getElementById('continuing-students').style.display !== 'none') {
                    loadContinuingStudents();
                }
            } else {
                throw new Error(result.message || 'Failed to update enrollment status');
            }
        } catch (error) {
            console.error("Error during enrollment approval:", error);
            alert("An error occurred during the approval process: " + error.message);
        }
    });
});

  // Temporary buttons (only for Under Review students)
  document.querySelectorAll(".temporary-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      selectedLRN = btn.dataset.id;
      const studentName = btn.dataset.name || "this student";
      document.getElementById("temporaryStudentName").textContent = `Temporary Enrollment for: ${studentName}`;
      document.getElementById("temporaryModal").style.display = "flex";
    });
  });

  // Reject buttons
  document.querySelectorAll(".reject-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      selectedLRN = btn.dataset.id;
      const studentName = btn.dataset.name || "this student";
      document.getElementById("rejectStudentName").textContent = `Rejecting: ${studentName}`;
      document.getElementById("rejectModal").style.display = "flex";
    });
  });
}

document.getElementById("searchEvaluation").addEventListener("input", renderEvaluation);
document.getElementById("entriesEvaluation").addEventListener("change", renderEvaluation);

let selectedLRN = null;

// In dashboard.js

document.getElementById("cancelTemporaryBtn").addEventListener("click", () => {
  document.getElementById("temporaryModal").style.display = "none";
  resetTemporaryFields();
});

document.getElementById("confirmTemporaryBtn").addEventListener("click", async () => {
    const selectedReason = document.getElementById("temporaryReasonSelect").value;
    const customReason = document.getElementById("temporaryCustomReason").value.trim();
    const reason = selectedReason === "Other" ? customReason : selectedReason;

    if (!reason) {
        alert("⚠️ Please enter or select a reason for temporary enrollment.");
        return;
    }

    // Find student data for password generation
    const student = allEvaluationStudents.find(s => s.LRN === selectedLRN);
    if (!student) {
        alert("Error: Could not find student data.");
        return;
    }

    try {
        const lastName = student.lastname.trim();
        const lastFourOfLRN = student.LRN.slice(-4);
        const plainTextPassword = `SV8B-${lastName}${lastFourOfLRN}`;

        const response = await authFetch(`${API_BASE}/api/enrollees/update-status`, {
            method: "POST",
            body: JSON.stringify({ 
                LRN: selectedLRN, 
                status: "Temporary Enrolled", 
                reason: reason,
                plainPassword: plainTextPassword
            }),
        });

        const result = await response.json();
        
        if (response.ok) {
            if (result.password) {
                alert(`${result.message}\n\n${result.password}`);
            } else {
                alert(result.message);
            }

            document.getElementById("temporaryModal").style.display = "none";
            resetTemporaryFields();
            fetchEvaluation();
            loadDashboardData();
        } else {
            throw new Error(result.message || 'Failed to update enrollment status');
        }
    } catch (error) {
        console.error("Error during temporary enrollment:", error);
        alert("An error occurred during temporary enrollment.");
    }
});

const temporaryReasonSelect = document.getElementById("temporaryReasonSelect");
const temporaryCustomReason = document.getElementById("temporaryCustomReason");

temporaryReasonSelect.addEventListener("change", () => {
  if (temporaryReasonSelect.value === "Other") {
    temporaryCustomReason.style.display = "block";
  } else {
    temporaryCustomReason.style.display = "none";
    temporaryCustomReason.value = "";
  }
});

function resetTemporaryFields() {
  temporaryReasonSelect.value = temporaryReasonSelect.options[0].value;
  temporaryCustomReason.value = "";
  temporaryCustomReason.style.display = "none";
}

document.getElementById("cancelRejectBtn").addEventListener("click", () => {
  document.getElementById("rejectModal").style.display = "none";
  resetRejectFields();
});

document.getElementById("confirmRejectBtn").addEventListener("click", async () => {
  const selectedReason = document.getElementById("rejectReasonSelect").value;
  const customReason = document.getElementById("rejectCustomReason").value.trim();
  const reason = selectedReason === "Other" ? customReason : selectedReason;

  if (!reason) {
    alert("⚠️ Please enter or select a rejection reason.");
    return;
  }

  const res = await authFetch(`${API_BASE}/api/enrollees/update-status`, {
    method: "POST",
    body: JSON.stringify({ LRN: selectedLRN, status: "Rejected", reason }),
  });

  const result = await res.json();
  alert(result.message);

  document.getElementById("rejectModal").style.display = "none";
  resetRejectFields();
  fetchEvaluation();
});

// ✅ Show textarea only if "Other" is selected
const rejectReasonSelect = document.getElementById("rejectReasonSelect");
const rejectCustomReason = document.getElementById("rejectCustomReason");

rejectReasonSelect.addEventListener("change", () => {
  if (rejectReasonSelect.value === "Other") {
    rejectCustomReason.style.display = "block";
  } else {
    rejectCustomReason.style.display = "none";
    rejectCustomReason.value = "";
  }
});

// ✅ Reset fields function
function resetRejectFields() {
  rejectReasonSelect.value = rejectReasonSelect.options[0].value;
  rejectCustomReason.value = "";
  rejectCustomReason.style.display = "none";
}

// ============================
// CONTINUING STUDENTS MANAGEMENT
// ============================
let allContinuingStudents = [];

async function loadContinuingStudents() {
    try {
        console.log("Starting to load continuing students...");
        
        const tbody = document.getElementById('secondSemesterBody');
        if (!tbody) {
            console.error('Second semester table body not found');
            return;
        }
        
        // Show loading state
        tbody.innerHTML = '<tr><td colspan="8">Loading enrolled students...</td></tr>';
        
        // Fetch enrolled students from your API
        const response = await authFetch(`${API_BASE}/api/enrollees/secondsemester`);
        if (!response.ok) throw new Error(`HTTP error! status: ${response.status}`);
        
        const students = await response.json();
        console.log("Students data received:", students);
        
        // Safely update statistics - check if elements exist first
        const enrolledCount = document.getElementById('totalEnrolled');
        const pendingCount = document.getElementById('pendingCount');
        const rejectedCount = document.getElementById('rejectedCount');
        
        if (enrolledCount) enrolledCount.textContent = students.length;
        if (pendingCount) pendingCount.textContent = 0;
        if (rejectedCount) rejectedCount.textContent = 0;
        
        // Clear existing rows
        tbody.innerHTML = '';
        
        if (students.length === 0) {
            tbody.innerHTML = '<tr><td colspan="8">No enrolled students found.</td></tr>';
            return;
        }
        
        // Store for search functionality
        allContinuingStudents = students;
        
        // Populate table with enrolled students
        renderContinuingStudents();
        
        // Safely update pagination info
        const showingCount = document.getElementById('showingCount');
        const totalCount = document.getElementById('totalCount');
        
        if (showingCount) showingCount.textContent = students.length;
        if (totalCount) totalCount.textContent = students.length;
        
    } catch (error) {
        console.error('Error loading continuing students:', error);
        const tbody = document.getElementById('secondSemesterBody');
        if (tbody) {
            tbody.innerHTML = `
                <tr>
                    <td colspan="8" style="color: red;">
                        Error loading students: ${error.message}
                        <br><small>Check console for details</small>
                    </td>
                </tr>
            `;
        }
    }
}

// ============================
// Utility Functions
// ============================

// Format date for display
function formatDate(dateString) {
  if (!dateString) return 'N/A';
  
  try {
    const date = new Date(dateString);
    
    // Check if date is valid
    if (isNaN(date.getTime())) {
      return 'Invalid Date';
    }
    
    // Format as MM/DD/YYYY
    const month = String(date.getMonth() + 1).padStart(2, '0');
    const day = String(date.getDate()).padStart(2, '0');
    const year = date.getFullYear();
    
    return `${month}/${day}/${year}`;
  } catch (error) {
    console.error('Error formatting date:', error);
    return 'N/A';
  }
}

// Alternative: Format date in a more readable way
function formatDateLong(dateString) {
  if (!dateString) return 'N/A';
  
  try {
    const date = new Date(dateString);
    
    if (isNaN(date.getTime())) {
      return 'Invalid Date';
    }
    
    const options = { 
      year: 'numeric', 
      month: 'long', 
      day: 'numeric' 
    };
    
    return date.toLocaleDateString('en-US', options);
  } catch (error) {
    console.error('Error formatting date:', error);
    return 'N/A';
  }
}

// Update the renderContinuingStudents function
function renderContinuingStudents() {
    const searchInput = document.getElementById('searchSecondSemester');
    const entriesSelect = document.getElementById('entriesSecondSemester');
    
    const searchTerm = searchInput ? searchInput.value.toLowerCase() : '';
    const entriesCount = entriesSelect ? parseInt(entriesSelect.value, 10) : 25;
    
    const tbody = document.getElementById('secondSemesterBody');
    if (!tbody) return;
    
    const filteredData = allContinuingStudents.filter(student => {
        const fullName = (student.firstname + " " + student.lastname).toLowerCase();
        const matchesSearch = 
            fullName.includes(searchTerm) ||
            (student.LRN && student.LRN.toLowerCase().includes(searchTerm)) ||
            (student.strand && student.strand.toLowerCase().includes(searchTerm)) ||
            (student.student_type && student.student_type.toLowerCase().includes(searchTerm));
        
        return matchesSearch;
    }).slice(0, entriesCount);

    tbody.innerHTML = '';

    if (filteredData.length === 0) {
        tbody.innerHTML = '<tr><td colspan="8">No matching students found.</td></tr>';
        return;
    }

    filteredData.forEach((student, index) => {
        const row = document.createElement('tr');
        row.innerHTML = `
            <td>${index + 1}</td>
            <td>${student.LRN || 'N/A'}</td>
            <td>${student.lastname || ''}, ${student.firstname || ''} ${student.middlename || ''}</td>
            <td>${student.strand || 'N/A'}</td>
            <td>${getYearLevel(student)}</td>
            <td>${formatDate(student.created_at) || 'N/A'}</td>
            <td>
                <span class="status-badge ${student.enrollment_status === 'Temporary Enrolled' ? 'temporary' : 'enrolled'}">
                    ${student.enrollment_status}
                </span>
            </td>
            <td>
                <button class="btn-action approve-btn" data-id="${student.LRN}">
                    <i class="fa-solid fa-check"></i> Approve
                </button>
                <button class="btn-action reject-btn" data-id="${student.LRN}" data-name="${student.lastname || ''}, ${student.firstname || ''}">
                    <i class="fa-solid fa-times"></i> Reject
                </button>
            </td>
        `;
        tbody.appendChild(row);
    });
    
    // Add event listeners to action buttons
    attachContinuingStudentsActionListeners();
}

function attachContinuingStudentsActionListeners() {
    // Approve buttons
    document.querySelectorAll('.approve-btn').forEach(btn => {
        btn.addEventListener('click', async function() {
            const studentId = this.getAttribute('data-id');
            const student = allContinuingStudents.find(s => s.LRN === studentId);
            
            if (student) {
                await approveContinuingStudent(studentId, student);
            }
        });
    });
}

async function approveContinuingStudent(studentId, student) {
    if (!confirm(`✅ Approve ${student.firstname} ${student.lastname} for 2nd Semester enrollment?`)) return;

    try {
        const response = await authFetch(`${API_BASE}/api/enrollees/students/approve`, {
            method: "POST",
            headers: {
                "Content-Type": "application/json"
            },
            body: JSON.stringify({ 
                LRN: studentId 
            })
        });

        const result = await response.json();
        
        if (response.ok && result.success) {
            // Show password if generated
            if (result) {
                alert(`${result.message}`);
            } else {
                alert(result.message);
            }
            
            // Refresh the data
            loadContinuingStudents();
            loadDashboardData();
            
        } else {
            throw new Error(result.error || 'Failed to approve student');
        }
        
    } catch (error) {
        console.error('Error approving student:', error);
        alert('Error approving student: ' + error.message);
    }
}

// Helper function to determine year level
function getYearLevel(student) {
    if (student.year_level) {
        return student.year_level;
    }
    if (student.yearlevel) {
        return student.yearlevel;
    }
    return 'Grade 11';
}

// Function to view student details
function viewContinuingStudentDetails(student) {
    const modal = document.getElementById('studentDetailsModal');
    const content = document.getElementById('studentDetailsContent');
    
    // Populate modal with student data
    content.innerHTML = `
        <div class="student-info">
            <div class="info-group">
                <label>LRN:</label>
                <span>${student.LRN || 'N/A'}</span>
            </div>
            <div class="info-group">
                <label>Name:</label>
                <span>${student.lastname || ''}, ${student.firstname || ''} ${student.middlename || ''} ${student.suffix || ''}</span>
            </div>
            <div class="info-group">
                <label>Strand:</label>
                <span>${student.strand || 'N/A'}</span>
            </div>
            <div class="info-group">
                <label>Year Level:</label>
                <span>${getYearLevel(student)}</span>
            </div>
            <div class="info-group">
                <label>Enrollment Status:</label>
                <span class="status-badge ${student.enrollment_status === 'Temporary Enrolled' ? 'temporary' : 'enrolled'}">
                    ${student.enrollment_status}
                </span>
            </div>
            <div class="info-group">
                <label>Contact Number:</label>
                <span>${student.cpnumber || 'N/A'}</span>
            </div>
            <div class="info-group">
                <label>Address:</label>
                <span>${student.home_add || 'N/A'}</span>
            </div>
            <div class="info-group">
                <label>Student Type:</label>
                <span>${student.student_type || 'N/A'}</span>
            </div>
            <div class="info-group">
                <label>Enrollment Date:</label>
                <span>${formatDate(student.created_at) || 'N/A'}</span>
            </div>
        </div>
    `;
    
    // Show the modal
    modal.style.display = 'block';
    
    // Close modal functionality
    document.getElementById('closeStudentDetailsModal').onclick = function() {
        modal.style.display = 'none';
    };
    
    // Close when clicking outside
    window.onclick = function(event) {
        if (event.target === modal) {
            modal.style.display = 'none';
        }
    };
}

// Function to reject enrollment for continuing students
async function rejectContinuingStudent(studentId, studentName) {
    if (confirm(`Are you sure you want to reject ${studentName}'s enrollment? This action cannot be undone.`)) {
        try {
            const response = await authFetch(`${API_BASE}/api/enrollees/update-status`, {
                method: "POST",
                body: JSON.stringify({ 
                    LRN: studentId, 
                    status: "Rejected",
                    reason: "Rejected during 2nd semester enrollment review"
                }),
            });
            
            const result = await response.json();
            
            if (response.ok) {
                alert(`Enrollment rejected for ${studentName}`);
                // Refresh the table
                loadContinuingStudents();
                // Also refresh dashboard stats
                loadDashboardData();
            } else {
                throw new Error(result.message || 'Failed to update enrollment status');
            }
            
        } catch (error) {
            console.error('Error rejecting enrollment:', error);
            alert('Error rejecting enrollment. Please try again.');
        }
    }
}

// ============================
// Document Summary
// ============================
// Update the loadDocuments function to include search functionality
async function loadDocuments() {
  try {
    const res = await authFetch(`${API_BASE}/api/enrollees/documents`);
    if (!res.ok) throw new Error("Failed to load documents");
    const data = await res.json();
    
    // Store all documents for search functionality
    window.allDocumentRecords = data;
    
    renderDocuments();
  } catch (err) {
    console.error("Error loading documents:", err);
    const tbody = document.getElementById("documentsBody");
    if (tbody) tbody.innerHTML = `<tr><td colspan="7">Error loading documents.</td></tr>`;
  }
}

// Add search functionality for documents
function setupDocumentSearch() {
  const searchInput = document.getElementById('searchDocuments');
  if (searchInput) {
    searchInput.addEventListener('input', renderDocuments);
  }
}

// Update renderDocuments function to include search
function renderDocuments() {
  const searchTerm = document.getElementById('searchDocuments')?.value.toLowerCase() || '';
  const tbody = document.getElementById("documentsBody");
  if (!tbody) return;

  let filteredData = window.allDocumentRecords || [];
  
  if (searchTerm) {
    filteredData = filteredData.filter(student => {
      const fullName = (student.fullname || '').toLowerCase();
      return (
        fullName.includes(searchTerm) ||
        (student.LRN && student.LRN.toLowerCase().includes(searchTerm)) ||
        (student.strand && student.strand.toLowerCase().includes(searchTerm)) ||
        (student.enrollment_status && student.enrollment_status.toLowerCase().includes(searchTerm))
      );
    });
  }

  tbody.innerHTML = "";

  if (!filteredData || filteredData.length === 0) {
    tbody.innerHTML = `<tr><td colspan="7">No records found.</td></tr>`;
    return;
  }

  filteredData.forEach((s) => {
    tbody.innerHTML += `
      <tr>
        <td>${s.id}</td>
        <td>${s.fullname || 'N/A'}</td>
        <td>${s.strand || 'N/A'}</td>
        <td>${s.enrollment_status || 'N/A'}</td>
        <td>${s.form137 ? "✅" : "❌"}</td>
        <td>${s.good_moral ? "✅" : "❌"}</td>
        <td>${s.birth_cert ? "✅" : "❌"}</td>
      </tr>`;
  });
}

// Add search input to documents page HTML if not already present
// You'll need to add this to your documents.html page:
/*
<div class="search-box">
  <input type="text" id="searchDocuments" placeholder="Search by LRN, Name, Strand, or Status...">
  <i class="fas fa-search"></i>
</div>
*/

let currentStudent = null;
let currentDocumentType = null;

// Search student function
async function searchStudent() {
    const searchTerm = document.getElementById('studentSearch').value.trim();
    if (!searchTerm) {
        showNotification('Please enter LRN or student name', 'warning');
        return;
    }

    try {
        const res = await authFetch(`${API_BASE}/api/enrollees/search?term=${encodeURIComponent(searchTerm)}`);
        if (!res.ok) throw new Error('Search failed');
        const data = await res.json();

        const resultsDiv = document.getElementById('searchResults');
        const docSelection = document.getElementById('documentSelection');

        if (data.length === 0) {
            resultsDiv.innerHTML = '<div class="no-results">No students found</div>';
            docSelection.style.display = 'none';
            return;
        }

        resultsDiv.innerHTML = data.map(student => `
            <div class="student-result" onclick="selectStudent(${JSON.stringify(student).replace(/"/g, '&quot;')})">
                <div class="student-info">
                    <strong>${student.fullname}</strong>
                    <div class="student-details">
                        LRN: ${student.LRN} | ${student.strand} | ${student.grade_level}
                    </div>
                </div>
                <div class="student-status ${student.enrollment_status.toLowerCase()}">
                    ${student.enrollment_status}
                </div>
            </div>
        `).join('');

    } catch (err) {
        console.error('Search error:', err);
        showNotification('Error searching for student', 'error');
    }
}

// Select student function
function selectStudent(student) {
    currentStudent = student;
    document.getElementById('documentSelection').style.display = 'block';
    showNotification(`Selected: ${student.fullname}`, 'success');
}

// Generate document function
async function generateDocument(docType) {
    if (!currentStudent) {
        showNotification('Please select a student first', 'warning');
        return;
    }

    currentDocumentType = docType;
    
    try {
        const res = await authFetch(`${API_BASE}/api/enrollees/documents/generate/${docType}/${currentStudent.LRN}`);
        if (!res.ok) throw new Error('Failed to generate document');
        const data = await res.json();

        renderDocumentPreview(docType, data);
        
    } catch (err) {
        console.error('Document generation error:', err);
        showNotification('Error generating document', 'error');
    }
}

// Render document preview
function renderDocumentPreview(docType, data) {
    const previewContent = document.getElementById('previewContent');
    
    switch(docType) {
        case 'enrollment-certificate':
            previewContent.innerHTML = renderEnrollmentCertificate(data);
            break;
        case 'good-moral':
            previewContent.innerHTML = renderGoodMoralCertificate(data);
            break;
        case 'diploma':
            previewContent.innerHTML = renderDiploma(data);
            break;
        default:
            previewContent.innerHTML = `<p>Document template for ${docType} coming soon...</p>`;
    }

    document.getElementById('documentPreview').style.display = 'block';
}

// Certificate of Enrollment Template
function renderEnrollmentCertificate(data) {
    return `
        <div class="certificate enrollment-certificate">
            <div class="certificate-header">
                <div class="school-seal">
                    <!-- Add your school seal/logo here -->
                    <div class="seal-placeholder">SCHOOL SEAL</div>
                </div>
                <div class="school-info">
                    <h1>${data.schoolName}</h1>
                    <p>${data.schoolAddress}</p>
                    <p>School ID: ${data.schoolId} • Division: ${data.division} • Region: ${data.region}</p>
                </div>
            </div>

            <div class="certificate-body">
                <h2 class="certificate-title">CERTIFICATE OF ENROLLMENT</h2>
                
                <div class="certificate-content">
                    <p>To Whom It May Concern:</p>
                    
                    <p>This is to certify that <strong>${data.studentName}</strong>, 
                    with Learner Reference Number (LRN) <strong>${data.lrn}</strong>, 
                    is a bona fide student of ${data.schoolName}.</p>
                    
                    <div class="student-details">
                        <p><strong>Current Enrollment Details:</strong></p>
                        <ul>
                            <li>Grade Level: ${data.gradeLevel}</li>
                            <li>Strand: ${data.strand}</li>
                            <li>Section: ${data.section}</li>
                            <li>School Year: ${data.schoolYear}</li>
                        </ul>
                    </div>
                    
                    <p>This certification is issued upon the request of the above-named student for 
                    ${data.purpose || 'whatever legal purpose it may serve'}.</p>
                    
                    <p>Issued this ${data.currentDate} at ${data.schoolAddress}.</p>
                </div>

                <div class="signature-section">
                    <div class="signature-box">
                        <div class="signature-line"></div>
                        <p><strong>${data.registrarName}</strong><br>School Registrar</p>
                    </div>
                    <div class="signature-box">
                        <div class="signature-line"></div>
                        <p><strong>${data.principalName}</strong><br>School Principal</p>
                    </div>
                </div>
            </div>

            <div class="certificate-footer">
                <p><em>Not valid without school seal and authorized signatures</em></p>
            </div>
        </div>
    `;
}

// Good Moral Certificate Template
function renderGoodMoralCertificate(data) {
    return `
        <div class="certificate good-moral-certificate">
            <div class="certificate-header">
                <div class="school-seal">
                    <div class="seal-placeholder">SCHOOL SEAL</div>
                </div>
                <div class="school-info">
                    <h1>${data.schoolName}</h1>
                    <p>${data.schoolAddress}</p>
                </div>
            </div>

            <div class="certificate-body">
                <h2 class="certificate-title">CERTIFICATE OF GOOD MORAL CHARACTER</h2>
                
                <div class="certificate-content">
                    <p>To Whom It May Concern:</p>
                    
                    <p>This is to certify that <strong>${data.studentName}</strong>, 
                    with LRN <strong>${data.lrn}</strong>, is a student of ${data.schoolName} 
                    currently enrolled in ${data.gradeLevel}, ${data.strand}, 
                    Section ${data.section} for School Year ${data.schoolYear}.</p>
                    
                    <p>Based on our records and observation, the above-mentioned student has 
                    demonstrated good moral character and has conducted himself/herself in a 
                    manner worthy of recognition during his/her stay in this institution.</p>
                    
                    <p>This certification is issued upon the request of the student for 
                    ${data.purpose || 'whatever legal purpose it may serve'}.</p>
                    
                    <p>Given this ${data.dateIssued} at ${data.schoolAddress}.</p>
                </div>

                <div class="signature-section">
                    <div class="signature-box">
                        <div class="signature-line"></div>
                        <p><strong>${data.guidanceCounselor}</strong><br>Guidance Counselor</p>
                    </div>
                    <div class="signature-box">
                        <div class="signature-line"></div>
                        <p><strong>${data.principalName}</strong><br>School Principal</p>
                    </div>
                </div>
            </div>
        </div>
    `;
}

// Diploma Template
function renderDiploma(data) {
    return `
        <div class="certificate diploma">
            <div class="diploma-header">
                <div class="school-seal large">
                    <div class="seal-placeholder">OFFICIAL SEAL</div>
                </div>
                <div class="school-info">
                    <h1>${data.schoolName}</h1>
                    <p>${data.schoolAddress}</p>
                    <p>Republic of the Philippines</p>
                </div>
            </div>

            <div class="diploma-body">
                <h2 class="diploma-title">SENIOR HIGH SCHOOL DIPLOMA</h2>
                
                <div class="diploma-content">
                    <p class="award-text">This is to certify that</p>
                    <h3 class="graduate-name">${data.studentName}</h3>
                    <p class="award-text">has satisfactorily completed the requirements for</p>
                    <h4 class="strand-name">${data.track}</h4>
                    <p class="award-text">and is hereby awarded this</p>
                    <h4 class="diploma-type">SENIOR HIGH SCHOOL DIPLOMA</h4>
                    
                    <div class="diploma-details">
                        <p>School Year: ${data.schoolYear}</p>
                        <p>General Average: ${data.generalAverage}</p>
                        <p>Honors: ${data.honors}</p>
                    </div>
                    
                    <p class="completion-date">Given this ${data.completionDate}</p>
                </div>

                <div class="diploma-signatures">
                    <div class="signature-box">
                        <div class="signature-line"></div>
                        <p><strong>${data.registrarName}</strong><br>Registrar</p>
                    </div>
                    <div class="signature-box">
                        <div class="signature-line"></div>
                        <p><strong>${data.principalName}</strong><br>School Principal</p>
                    </div>
                </div>
            </div>

            <div class="diploma-footer">
                <p><em>This diploma is not valid without the official school seal and signatures</em></p>
            </div>
        </div>
    `;
}

// Print document function
function printDocument() {
    const previewContent = document.getElementById('previewContent');
    const printWindow = window.open('', '_blank');
    
    printWindow.document.write(`
        <!DOCTYPE html>
        <html>
        <head>
            <title>Print Document</title>
            <style>
                body { 
                    margin: 0; 
                    padding: 20px; 
                    font-family: 'Times New Roman', serif;
                    background: white;
                }
                .certificate { 
                    border: 3px double #000; 
                    padding: 40px; 
                    margin: 0 auto;
                    max-width: 8.5in;
                    background: white;
                    position: relative;
                }
                .school-info h1 { 
                    margin: 0; 
                    font-size: 24px; 
                    text-align: center;
                }
                .certificate-title, .diploma-title { 
                    text-align: center; 
                    text-decoration: underline;
                    margin: 20px 0;
                }
                .signature-section, .diploma-signatures {
                    display: flex;
                    justify-content: space-around;
                    margin-top: 60px;
                }
                .signature-box { 
                    text-align: center; 
                }
                .signature-line { 
                    border-bottom: 1px solid #000; 
                    width: 200px; 
                    margin-bottom: 5px;
                }
                @media print {
                    body { margin: 0; padding: 0; }
                    .certificate { border: none; padding: 0; }
                    .no-print { display: none; }
                }
            </style>
        </head>
        <body>
            ${previewContent.innerHTML}
            <script>
                window.onload = function() {
                    window.print();
                    setTimeout(() => window.close(), 500);
                }
            </script>
        </body>
        </html>
    `);
    
    printWindow.document.close();
}

// Close preview
function closePreview() {
    document.getElementById('documentPreview').style.display = 'none';
}

// Enter key support for search
document.getElementById('studentSearch').addEventListener('keypress', function(e) {
    if (e.key === 'Enter') {
        searchStudent();
    }
});

// ============================
// ANNOUNCEMENT MANAGEMENT
// ============================
const addAnnouncementBtn = document.getElementById("addAnnouncementBtn");
const announcementModal = document.getElementById("announcementModal");
const closeAnnouncementModal = document.getElementById("closeAnnouncementModal");
const announcementForm = document.getElementById("announcementForm");
const announcementBody = document.getElementById("announcementBody");
const filterStatus = document.getElementById("filterStatus");
const searchAnnouncements = document.getElementById("searchAnnouncements");
const announcementCategory = document.getElementById("announcementCategory");
const announcementTemplate = document.getElementById("announcementTemplate");
const announcementTitle = document.getElementById("announcementTitle");
const announcementMessage = document.getElementById("announcementMessage");
const announcementShort = document.getElementById("announcementShort");
const publishDate = document.getElementById("publishDate");
const expireDate = document.getElementById("expireDate");
const announcementStatus = document.getElementById("announcementStatus");

const API_URL = `${API_BASE}/api/announcements`;
let editId = null;
let allAnnouncements = [];

const ANNOUNCEMENT_CATEGORIES = [
  { value: "academic", label: "Academic" },
  { value: "events", label: "Events" },
  { value: "enrollment", label: "Enrollment" },
  { value: "scholarship", label: "Scholarship" },
  { value: "general", label: "General Updates" },
];

const ANNOUNCEMENT_TEMPLATES = [
  {
    id: "enroll-deadline",
    title: "Enrollment Deadline Reminder",
    message:
      "Reminder: Enrollment for [SCHOOL_YEAR] closes on [DATE]. Please complete all required documents and proceed to the registrar. For inquiries, contact the enrollment office.",
  },
  {
    id: "event-invite",
    title: "Event Invitation: [EVENT_NAME]",
    message:
      "You are invited to [EVENT_NAME] on [DATE] at [VENUE]. Join us for activities and guest speakers. Please register at [REG_LINK] if required.",
  },
  {
    id: "schedule-change",
    title: "Schedule Update for [DATE]",
    message:
      "Notice: Classes on [DATE] will be [suspended/rescheduled] due to [REASON]. Please check with your adviser for rescheduling information.",
  },
  {
    id: "memo-attachment",
    title: "Official Memo: [SUBJECT]",
    message:
      "Please see the attached memo for full details regarding [SUBJECT]. Download the file for the complete instructions and contact the office for clarifications.",
  },
];

function populateAnnouncementControls() {
  if (announcementCategory) {
    announcementCategory.innerHTML = ANNOUNCEMENT_CATEGORIES.map((c) => `<option value="${c.value}">${c.label}</option>`).join("");
  }
  if (announcementTemplate) {
    announcementTemplate.innerHTML = `<option value="">— Select template (optional) —</option>` + ANNOUNCEMENT_TEMPLATES.map((t) => `<option value="${t.id}">${t.title}</option>`).join("");
  }
}

if (addAnnouncementBtn) {
  addAnnouncementBtn.addEventListener("click", () => {
    document.getElementById("modalTitle").textContent = "Create Announcement";
    announcementForm.reset();
    document.querySelector("[name='id']").value = "";
    editId = null;
    publishDate.value = "";
    expireDate.value = "";
    announcementShort.value = "";
    announcementTemplate.value = "";
    announcementCategory.value = ANNOUNCEMENT_CATEGORIES[0].value;
    announcementModal.classList.add("show");
    const f = announcementForm.querySelector("input[type='file']");
    if (f) f.value = "";
  });
}
if (closeAnnouncementModal) {
  closeAnnouncementModal.addEventListener("click", () => announcementModal.classList.remove("show"));
}
window.addEventListener("click", (e) => {
  if (e.target === announcementModal) announcementModal.classList.remove("show");
});
if (announcementTemplate) {
  announcementTemplate.addEventListener("change", () => {
    const selectedId = announcementTemplate.value;
    if (!selectedId) return;
    const t = ANNOUNCEMENT_TEMPLATES.find((x) => x.id === selectedId);
    if (!t) return;
    const replace = editId ? confirm("Replace current message with the selected template?") : true;
    if (replace) {
      if (!editId) announcementTitle.value = t.title;
      announcementMessage.value = t.message;
      if (!announcementShort.value) announcementShort.value = generateShort(announcementMessage.value);
      announcementMessage.focus();
    }
  });
}

function generateShort(text, len = 150) {
  if (!text) return "";
  const cleaned = text.replace(/\s+/g, " ").trim();
  if (cleaned.length <= len) return cleaned;
  const slice = cleaned.slice(0, len);
  const lastPeriod = slice.lastIndexOf(".");
  if (lastPeriod > Math.floor(len * 0.5)) return slice.slice(0, lastPeriod + 1);
  const lastSpace = slice.lastIndexOf(" ");
  return (lastSpace > 0 ? slice.slice(0, lastSpace) : slice) + "...";
}

let manualShortEdited = false;
if (announcementShort) {
  announcementShort.addEventListener("input", () => {
    manualShortEdited = true;
  });
}
if (announcementMessage) {
  announcementMessage.addEventListener("input", () => {
    if (!manualShortEdited) announcementShort.value = generateShort(announcementMessage.value, 140);
  });
}

// Load Announcements
async function loadAnnouncements() {
  try {
    const res = await authFetch(API_URL);
    if (!res.ok) throw new Error("Could not fetch announcements");
    allAnnouncements = await res.json();
    renderAnnouncements();
  } catch (err) {
    console.error("Error loading announcements:", err);
    if (announcementBody) announcementBody.innerHTML = `<tr><td colspan="9">Error loading announcements.</td></tr>`;
  }
}

// Update the renderAnnouncements function to include better search
function renderAnnouncements() {
  const statusFilter = filterStatus ? filterStatus.value : "all";
  const searchTerm = searchAnnouncements ? (searchAnnouncements.value || "").toLowerCase() : "";

  let filtered = allAnnouncements;
  
  if (statusFilter !== "all") {
    filtered = filtered.filter((a) => a.status === statusFilter);
  }
  
  if (searchTerm) {
    filtered = filtered.filter((a) => 
      (a.title || "").toLowerCase().includes(searchTerm) ||
      (a.category || "").toLowerCase().includes(searchTerm) ||
      (a.message || "").toLowerCase().includes(searchTerm) ||
      (a.short_description || "").toLowerCase().includes(searchTerm)
    );
  }

  if (!announcementBody) return;
  
  if (filtered.length === 0) {
    announcementBody.innerHTML = `<tr><td colspan="9">No announcements found.</td></tr>`;
    return;
  }

  // FIX: Make the table more compact and readable
  announcementBody.innerHTML = filtered
    .map((a) => {
      const fullMsg = a.message || "";
      // Shorter preview for better display
      const preview = fullMsg.length > 80 ? `${fullMsg.slice(0, 80)}...` : fullMsg;
      
      const imgPath = a.image_url || a.image;
      const imgBtn = imgPath 
        ? `<button class="view-image-btn" data-image="${imgPath}">📷 View</button>`
        : "No Image";
      
      const expires = a.expire_date ? a.expire_date.split("T")[0] : "-";
      const publish = a.publish_date ? a.publish_date.split("T")[0] : "-";
      const catLabel = (ANNOUNCEMENT_CATEGORIES.find((c) => c.value === a.category) || {}).label || a.category || "-";
      
      // Add featured badge in admin view
      const featuredBadge = a.is_featured ? ' <span class="featured-badge">⭐</span>' : '';

      return `
        <tr>
          <td>${a.id}</td>
          <td>${a.title}${featuredBadge}</td>
          <td>${catLabel}</td>
          <td title="${escapeHtml(fullMsg)}">${escapeHtml(preview)}</td>
          <td><span class="status-${a.status}">${a.status}</span></td>
          <td>${publish}</td>
          <td>${expires}</td>
          <td>${imgBtn}</td>
          <td>
            <button class="edit-btn" data-id="${a.id}">✏️ Edit</button>
            <button class="delete-btn" data-id="${a.id}">🗑 Delete</button>
          </td>
        </tr>`;
    })
    .join("");

  attachAnnouncementRowEvents();
}

function escapeHtml(str = "") {
  return str.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/'/g, "&#39;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

document.addEventListener("click", (e) => {
  if (e.target.classList.contains("view-doc-btn")) {
    const fileUrl = e.target.getAttribute("data-url");
    const modal = document.getElementById("evaluationDocModal");
    const previewContainer = document.getElementById("evaluationDocPreview");

    if (!fileUrl) {
      alert("No document uploaded.");
      return;
    }

    const modalContent = previewContainer.parentElement;
    previewContainer.style.display = 'none'; // Hide current element

    // Remove previous iframe if exists
    const oldIframe = modalContent.querySelector('iframe');
    if(oldIframe) oldIframe.remove();

    if (/\.(jpg|jpeg|png|gif|webp)$/i.test(fileUrl)) {
      previewContainer.src = fileUrl;
      previewContainer.style.display = 'block';
      modal.classList.add("show");
    } 
    else if (/\.pdf$/i.test(fileUrl)) {
      const cleanUrl = `${fileUrl}#toolbar=0&navpanes=0&scrollbar=0`;
      const newPreview = document.createElement("iframe");
      newPreview.src = cleanUrl;
      newPreview.style.width = "100%";
      newPreview.style.height = "80vh";
      newPreview.style.border = "none";
      modalContent.appendChild(newPreview);
      modal.classList.add("show");
    } 
    else {
      window.open(fileUrl, "_blank");
    }
  }
});

document.getElementById("closeEvaluationDocModal").addEventListener("click", () => {
  const modal = document.getElementById("evaluationDocModal");
  modal.classList.remove("show");
  // Also remove iframe to stop PDF loading in background
  const iframe = modal.querySelector('iframe');
  if(iframe) iframe.remove();
});

const imageModal = document.getElementById("imageModal");
const imagePreview = document.getElementById("announcementImagePreview");
const closeImageModal = document.getElementById("closeImageModal");

document.addEventListener("click", (e) => {
  if (e.target.classList.contains("view-image-btn")) {
    const imageUrl = e.target.getAttribute("data-image");
    if (imagePreview && imageModal) {
      imagePreview.src = imageUrl;
      imageModal.classList.add("show");
    }
  }
});

if (closeImageModal) {
  closeImageModal.addEventListener("click", () => {
    if (imageModal) imageModal.classList.remove("show");
    if (imagePreview) imagePreview.src = "";
  });
}
window.addEventListener("click", (e) => {
  if (e.target === imageModal) {
    imageModal.classList.remove("show");
    if (imagePreview) imagePreview.src = "";
  }
});

if (announcementForm) {
  announcementForm.addEventListener("submit", async (e) => {
    e.preventDefault();

    const formData = new FormData(announcementForm);
    if (announcementCategory) formData.set("category", announcementCategory.value);
    if (announcementShort) formData.set("short_description", announcementShort.value || generateShort(announcementMessage.value));

    const url = editId ? `${API_URL}/${editId}` : API_URL;
    const method = editId ? "PUT" : "POST";

    try {
      const res = await authFetch(url, { method, body: formData });
      const result = await res.json();

      if (!res.ok) throw new Error(result.message || `An error occurred: ${res.statusText}`);

      alert(result.message || "✅ Saved successfully!");
      announcementModal.classList.remove("show");
      loadAnnouncements();
      editId = null;
      manualShortEdited = false;
    } catch (err) {
      console.error("Failed to save announcement:", err);
      alert(err.message || "Failed to save announcement.");
    }
  });
}

function attachAnnouncementRowEvents() {
  document.querySelectorAll(".edit-btn").forEach((btn) =>
  btn.addEventListener("click", async () => {
    const id = btn.dataset.id;
    try {
      const res = await authFetch(`${API_URL}/${id}`);
      if (!res.ok) throw new Error("Announcement not found");
      const a = await res.json();

      // Populate form fields
      document.querySelector("#announcementForm [name='title']").value = a.title || "";
      document.querySelector("#announcementForm [name='message']").value = a.message || "";
      document.querySelector("#announcementForm [name='short_description']").value = a.short_description || "";
      document.querySelector("#announcementForm [name='status']").value = a.status || "active";
      document.querySelector("#announcementForm [name='id']").value = a.id || "";
      document.querySelector("#announcementForm [name='publish_date']").value = a.publish_date || "";
      if (announcementCategory) announcementCategory.value = a.category || ANNOUNCEMENT_CATEGORIES[0].value;
      if (publishDate) publishDate.value = a.publish_date ? a.publish_date.split("T")[0] : "";
      if (expireDate) expireDate.value = a.expire_date ? a.expire_date.split("T")[0] : "";
      
      // Set featured checkbox
      const featuredCheckbox = document.querySelector("#announcementForm [name='is_featured']");
      if (featuredCheckbox) {
        featuredCheckbox.checked = a.is_featured == true;
      }
      
      document.getElementById("modalTitle").textContent = "Edit Announcement";
      editId = id;
      manualShortEdited = !!a.short_description;
      announcementModal.classList.add("show");
    } catch (err) {
      alert(err.message || "Error loading announcement");
    }
  })
);

  document.querySelectorAll("#delete-announcement").forEach((btn) =>
    btn.addEventListener("click", async () => {
      if (!confirm("Are you sure you want to delete this announcement?")) return;
      const id = btn.dataset.id;
      try {
        const res = await authFetch(`${API_URL}/${id}`, { method: "DELETE" });
        if (!res.ok) throw new Error("Failed to delete the announcement.");
        alert("✅ Deleted successfully");
        loadAnnouncements();
      } catch (err) {
        alert(err.message || "Failed to delete.");
        console.error(err);
      }
    })
  );
}

if (filterStatus) filterStatus.addEventListener("change", renderAnnouncements);
if (searchAnnouncements) {
  searchAnnouncements.addEventListener("input", () => {
    clearTimeout(window.__annSearchTimer__);
    window.__annSearchTimer__ = setTimeout(renderAnnouncements, 250);
  });
}

// ================================
// ENROLLMENT AUTO-MANAGEMENT
// ===============================

async function checkAndUpdateEnrollmentStatus() {
  try {
    const today = new Date().toISOString().split('T')[0];
    
    const [firstSemData, secondSemData] = await Promise.all([
      authFetch(`${API_BASE}/api/FirstSemester/status`).then(res => res.json()),
      authFetch(`${API_BASE}/api/SecondSemester/status`).then(res => res.json())
    ]);

    // Check First Semester
    if (firstSemData.startDate && firstSemData.endDate) {
      const shouldBeOpen = today >= firstSemData.startDate && today <= firstSemData.endDate;
      const isCurrentlyOpen = firstSemData.status === 'open';
      
      if (shouldBeOpen && !isCurrentlyOpen) {
        await authFetch(`${API_BASE}/api/FirstSemester/toggle`, {
          method: "POST",
          body: JSON.stringify({ status: 'open' })
        });
        console.log('📅 Auto-opened First Semester enrollment');
      } else if (!shouldBeOpen && isCurrentlyOpen) {
        await authFetch(`${API_BASE}/api/FirstSemester/toggle`, {
          method: "POST", 
          body: JSON.stringify({ status: 'closed' })
        });
        console.log('📅 Auto-closed First Semester enrollment');
      }
    }

    // Check Second Semester
    if (secondSemData.startDate && secondSemData.endDate) {
      const shouldBeOpen = today >= secondSemData.startDate && today <= secondSemData.endDate;
      const isCurrentlyOpen = secondSemData.status === 'open';
      
      if (shouldBeOpen && !isCurrentlyOpen) {
        await authFetch(`${API_BASE}/api/SecondSemester/toggle`, {
          method: "POST",
          body: JSON.stringify({ status: 'open' })
        });
        console.log('📅 Auto-opened Second Semester enrollment');
      } else if (!shouldBeOpen && isCurrentlyOpen) {
        await authFetch(`${API_BASE}/api/SecondSemester/toggle`, {
          method: "POST",
          body: JSON.stringify({ status: 'closed' })
        });
        console.log('📅 Auto-closed Second Semester enrollment');
      }
    }

    const settingsPage = document.getElementById('settings');
    if ((firstSemData || secondSemData) && settingsPage.style.display !== 'none') {
      console.log('🔄 Refreshing settings UI...');
      await loadEnrollmentSettings();
    }
    
  } catch (err) {
    console.error('Error in auto enrollment check:', err);
  }
}

// Load all enrollment settings
async function loadEnrollmentSettings() {
  try {
    // Load both semesters in one call each - USE authFetch
    const [firstSemData, secondSemData] = await Promise.all([
      authFetch(`${API_BASE}/api/FirstSemester/status`).then(res => res.json()),
      authFetch(`${API_BASE}/api/SecondSemester/status`).then(res => res.json())
    ]);

    console.log('First Semester Data:', firstSemData); // Debug log
    console.log('Second Semester Data:', secondSemData); // Debug log

    updateFirstSemesterUI(firstSemData);
    updateSecondSemesterUI(secondSemData);
  } catch (err) {
    console.error("Failed to load enrollment settings:", err);
  }
}

// First Semester Functions
function updateFirstSemesterUI(data) {
  const isOpen = data.status === "open";

  document.getElementById('firstSemesterStatusText').textContent = 
    `Enrollment is currently ${isOpen ? 'OPEN' : 'CLOSED'}`;
  document.getElementById('firstSemesterStatusBadge').textContent = 
    isOpen ? 'OPEN' : 'CLOSED';
  document.getElementById('firstSemesterStatusBadge').className = 
    `status-badge ${isOpen ? 'open' : 'closed'}`;
  document.getElementById('toggleFirstSemesterBtn').textContent = 
    isOpen ? 'Close Enrollment' : 'Open Enrollment';
  document.getElementById('toggleFirstSemesterBtn').className = 
    isOpen ? 'btn-danger' : 'btn-success';

  // ✅ FIX: Convert ISO dates to YYYY-MM-DD format
  document.getElementById('firstSemesterStart').value = formatDateForInput(data.startDate);
  document.getElementById('firstSemesterEnd').value = formatDateForInput(data.endDate);
}

// Second Semester Functions
function updateSecondSemesterUI(data) {
  const isOpen = data.status === "open";

  document.getElementById('secondSemesterStatusText').textContent = 
    `Enrollment is currently ${isOpen ? 'OPEN' : 'CLOSED'}`;
  document.getElementById('secondSemesterStatusBadge').textContent = 
    isOpen ? 'OPEN' : 'CLOSED';
  document.getElementById('secondSemesterStatusBadge').className = 
    `status-badge ${isOpen ? 'open' : 'closed'}`;
  document.getElementById('toggleSecondSemesterBtn').textContent = 
    isOpen ? 'Close Enrollment' : 'Open Enrollment';
  document.getElementById('toggleSecondSemesterBtn').className = 
    isOpen ? 'btn-danger' : 'btn-success';

  // ✅ FIX: Convert ISO dates to YYYY-MM-DD format
  document.getElementById('secondSemesterStart').value = formatDateForInput(data.startDate);
  document.getElementById('secondSemesterEnd').value = formatDateForInput(data.endDate);
}

function formatDateForInput(dateString) {
  if (!dateString) return '';
  
  console.log('Formatting date:', dateString); // Debug
  
  // If it's already in YYYY-MM-DD format, return as-is
  if (/^\d{4}-\d{2}-\d{2}$/.test(dateString)) {
    return dateString;
  }
  
  // If it's in ISO format with time (like 2025-07-08T16:00:00.000Z)
  if (dateString.includes('T')) {
    return dateString.split('T')[0]; // Extract just the date part
  }
  
  // If it's in MM/DD/YYYY format, convert to YYYY-MM-DD
  if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(dateString)) {
    const [month, day, year] = dateString.split('/');
    return `${year}-${month.padStart(2, '0')}-${day.padStart(2, '0')}`;
  }
  
  // For any other format, try to parse it
  const date = new Date(dateString);
  if (isNaN(date.getTime())) {
    console.log('Invalid date:', dateString);
    return '';
  }
  
  // Format as YYYY-MM-DD
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  
  return `${year}-${month}-${day}`;
}

// Event Listeners for Settings Page
document.addEventListener('DOMContentLoaded', function() {
  const settingsLink = document.querySelector('[data-page="settings"]');
  if (settingsLink) {
    settingsLink.addEventListener('click', loadEnrollmentSettings);
  }
  
  // First Semester Controls
  document.getElementById('toggleFirstSemesterBtn')?.addEventListener('click', toggleFirstSemester);
  document.getElementById('saveFirstSemesterBtn')?.addEventListener('click', saveFirstSemesterDates);
  
  // Second Semester Controls
  document.getElementById('toggleSecondSemesterBtn')?.addEventListener('click', toggleSecondSemester);
  document.getElementById('saveSecondSemesterBtn')?.addEventListener('click', saveSecondSemesterDates);
});

// First Semester Toggle
async function toggleFirstSemester() {
  const currentStatus = document.getElementById('firstSemesterStatusBadge').textContent.toLowerCase();
  const newStatus = currentStatus === "open" ? "closed" : "open";

  if (!confirm(`Are you sure you want to MANUALLY ${newStatus} 1st semester enrollment?\n\nThis will override automatic date-based controls.`)) return;

  try {
    const res = await authFetch(`${API_BASE}/api/FirstSemester/toggle`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ status: newStatus }),
    });
    const result = await res.json();

    if (result.message) {
      alert(`✅ MANUAL OVERRIDE: ${result.message}`);
      loadEnrollmentSettings();
    }
  } catch (err) {
    console.error("Failed to update 1st semester enrollment status:", err);
    alert("Error updating enrollment status");
  }
}

// Second Semester Toggle
async function toggleSecondSemester() {
  const currentStatus = document.getElementById('secondSemesterStatusBadge').textContent.toLowerCase();
  const newStatus = currentStatus === "open" ? "closed" : "open";

  if (!confirm(`Are you sure you want to MANUALLY ${newStatus} 2nd semester enrollment?\n\nThis will override automatic date-based controls.`)) return;

  try {
    const res = await authFetch(`${API_BASE}/api/SecondSemester/toggle`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ status: newStatus }),
    });
    const result = await res.json();

    if (result.message) {
      alert(`✅ MANUAL OVERRIDE: ${result.message}`);
      loadEnrollmentSettings();
    }
  } catch (err) {
    console.error("Failed to update 2nd semester enrollment status:", err);
    alert("Error updating enrollment status");
  }
}

// Save First Semester Dates
async function saveFirstSemesterDates() {
  const startDate = document.getElementById('firstSemesterStart').value;
  const endDate = document.getElementById('firstSemesterEnd').value;
  
  if (!startDate || !endDate) {
    alert('Please set both start and end dates');
    return;
  }
  
  if (new Date(startDate) >= new Date(endDate)) {
    alert('End date must be after start date');
    return;
  }

  try {
    const res = await authFetch(`${API_BASE}/api/FirstSemester/dates`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ startDate, endDate }),
    });

    if (res.ok) {
      alert('1st semester dates saved successfully');
      // Optional: Reload to confirm dates were saved
      loadEnrollmentSettings();
    } else {
      const error = await res.json();
      alert(error.error || 'Error saving dates');
    }
  } catch (err) {
    console.error("Failed to save 1st semester dates:", err);
    alert("Error saving dates");
  }
}

// Save Second Semester Dates
async function saveSecondSemesterDates() {
  const startDate = document.getElementById('secondSemesterStart').value;
  const endDate = document.getElementById('secondSemesterEnd').value;
  
  if (!startDate || !endDate) {
    alert('Please set both start and end dates');
    return;
  }
  
  if (new Date(startDate) >= new Date(endDate)) {
    alert('End date must be after start date');
    return;
  }

  try {
    const res = await authFetch(`${API_BASE}/api/SecondSemester/dates`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ startDate, endDate }),
    });

    if (res.ok) {
      alert('2nd semester dates saved successfully');
      // Optional: Reload to confirm dates were saved
      loadEnrollmentSettings();
    } else {
      const error = await res.json();
      alert(error.error || 'Error saving dates');
    }
  } catch (err) {
    console.error("Failed to save 2nd semester dates:", err);
    alert("Error saving dates");
  }
}

// ===========================
// 🌟 STRAND MANAGEMENT
// ===========================
const strandModal = document.getElementById("strandModal");
const addStrandBtn = document.getElementById("addStrandBtn");
const closeStrandModal = document.getElementById("closeStrandModal");
const cancelStrandBtn = document.getElementById("cancelStrandBtn");
const strandForm = document.getElementById("strandForm");
const strandList = document.getElementById("strandList");
const searchStrand = document.getElementById("searchStrand");

let strands = [];

async function loadStrands() {
  try {
    const res = await authFetch(`${API_BASE}/api/strands`);
    if (!res.ok) throw new Error("Failed to load strands");
    strands = await res.json();
    renderStrands();
    populateStrandDropdowns(); // <-- New call here
  } catch (err) {
    console.error("Error loading strands:", err);
    if (strandList) strandList.innerHTML = `<tr><td colspan="5">Error loading strands.</td></tr>`;
  }
}

// Update the renderStrands function
function renderStrands() {
  const filter = searchStrand.value.toLowerCase();
  if (!strandList) return;
  
  const filtered = strands.filter(
    (s) => 
      s.strand_code.toLowerCase().includes(filter) || 
      s.strand_name.toLowerCase().includes(filter) ||
      (s.description && s.description.toLowerCase().includes(filter))
  );
  
  if (filtered.length === 0) {
    strandList.innerHTML = `<tr><td colspan="5">No strands found.</td></tr>`;
    return;
  }
  
  strandList.innerHTML = filtered.map((s, i) => `
    <tr>
      <td>${i + 1}</td>
      <td>${s.strand_code}</td>
      <td>${s.strand_name}</td>
      <td>${s.description || "—"}</td>
      <td>
        <button class="edit-btn" onclick="editStrand(${s.id})">✏️</button>
        <button class="delete-btn" onclick="deleteStrand(${s.id})">🗑️</button>
      </td>
    </tr>
  `).join('');
}

// New function to populate the dropdown in the enrollee modal
function populateStrandDropdowns() {
  const enrolleeStrandSelect = document.getElementById('enrolleeStrand');
  if (!enrolleeStrandSelect) return;
  if (strands.length > 0) {
    enrolleeStrandSelect.innerHTML = `<option value="">-- Select a Strand --</option>` +
        strands.map(s => `<option value="${s.strand_code}">${s.strand_name} (${s.strand_code})</option>`).join('');
  } else {
    enrolleeStrandSelect.innerHTML = '<option value="">No strands available</option>';
  }
}

if (addStrandBtn) {
  addStrandBtn.addEventListener("click", () => {
    strandForm.reset();
    document.getElementById("strandId").value = "";
    document.getElementById("strandModalTitle").textContent = "Add Strand";
    strandModal.classList.add("show");
  });
}

[closeStrandModal, cancelStrandBtn].forEach((btn) => btn?.addEventListener("click", () => strandModal.classList.remove("show")));
window.addEventListener("click", (e) => {
  if (e.target === strandModal) strandModal.classList.remove("show");
});

strandForm.addEventListener("submit", async (e) => {
  e.preventDefault();
  const id = document.getElementById("strandId").value;
  const strand = {
    strand_code: document.getElementById("strandCode").value.trim(),
    strand_name: document.getElementById("strandName").value.trim(),
    description: document.getElementById("strandDesc").value.trim(),
  };

  const method = id ? "PUT" : "POST";
  const url = id ? `${API_BASE}/api/strands/${id}` : `${API_BASE}/api/strands`;

  try {
    const res = await authFetch(url, { method, body: JSON.stringify(strand) });
    if (!res.ok) throw new Error("Failed to save strand");
    strandModal.classList.remove("show");
    loadStrands(); // This will also re-populate the dropdown
  } catch (err) {
    console.error("Save strand error:", err);
    alert("Failed to save strand");
  }
});

window.editStrand = async (id) => {
  const s = strands.find((str) => str.id === id);
  if (!s) return;
  document.getElementById("strandId").value = s.id;
  document.getElementById("strandCode").value = s.strand_code;
  document.getElementById("strandName").value = s.strand_name;
  document.getElementById("strandDesc").value = s.description || "";
  document.getElementById("strandModalTitle").textContent = "Edit Strand";
  strandModal.classList.add("show");
};

window.deleteStrand = async (id) => {
  if (!confirm("Delete this strand?")) return;
  try {
    const res = await authFetch(`${API_BASE}/api/strands/${id}`, { method: "DELETE" });
    if (!res.ok) throw new Error("Failed to delete strand");
    loadStrands(); // This will also re-populate the dropdown
  } catch (err) {
    console.error("Delete strand error:", err);
    alert("Failed to delete strand");
  }
};

if (searchStrand) searchStrand.addEventListener("input", renderStrands);

// ============================
// Logout Functionality
// ============================
function setupLogout() {
  const logoutBtn = document.getElementById('logoutBtn');
  if (logoutBtn) {
    logoutBtn.addEventListener('click', (e) => {
      e.preventDefault();
      logout();
    });
  }
}

function logout() {
  const roleName = currentUserRole.replace('_', ' ').toUpperCase();
  if (confirm(`Are you sure you want to logout?\n\nYou are currently logged in as: ${roleName}`)) {
    // Clear all stored data
    localStorage.removeItem('token');
    localStorage.removeItem('admin');
    localStorage.removeItem('userRole');
    
    // Optional: Show logout message
    alert('You have been logged out successfully.');
    
    // Redirect to login page
    window.location.href = 'index.html';
  }
}

document.addEventListener('keydown', (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key === 'l') {
    e.preventDefault();
    logout();
  }
});

// ============================
// Initialize Everything
// ============================
document.addEventListener("DOMContentLoaded", async () => {
  // Ensure token exists
  if (!getToken()) {
    window.location.href = "index.html";
    return;
  }

  // Initialize systems
  currentUserRole = getUserRoleFromToken() || 'super_admin';
  initializeRoleBasedUI();
  setupLogout(); // ✅ Add this line

  switchPage("dashboard");
  loadDashboardData();
  fetchNewEnrollees();
  fetchEvaluation();
  
  // Only load these if user has access
  if (canAccessPage('students')) fetchStudentList();
  if (canAccessPage('documents')) loadDocuments();
  if (canAccessPage('announcement')) {
    populateAnnouncementControls();
    loadAnnouncements();
  }
  if (canAccessPage('strands')) loadStrands();
  if (canAccessPage('settings')) loadEnrollmentSettings();

  await checkAndUpdateEnrollmentStatus();
  setInterval(checkAndUpdateEnrollmentStatus, 10000);
  setInterval(loadDashboardData, 5000);
});
