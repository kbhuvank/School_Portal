/* ==========================================================================
   menu.js — Interactive Menu Modals (Bootstrap 5 + fetch() AJAX)
   Written in clean, beginner-friendly vanilla JavaScript.
   ========================================================================== */

/**
 * Safely escape HTML special characters before inserting dynamic Excel data
 * into the DOM (prevents broken layout or XSS from special characters).
 */
function escapeHtml(value) {
    const str = value === null || value === undefined ? "" : String(value);
    return str
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
}

function renderLoading(colorClass, text) {
    return `
        <div class="text-center py-4">
            <div class="spinner-border text-${colorClass}" role="status"></div>
            <p class="text-muted small mt-2 mb-0">${escapeHtml(text)}</p>
        </div>
    `;
}

function renderAlert(type, message) {
    const icon = type === "danger" ? "exclamation-triangle-fill"
        : type === "warning" ? "info-circle-fill"
        : "check-circle-fill";
    return `
        <div class="alert alert-${type} border-0 rounded-3 d-flex align-items-start gap-2 mb-0" role="alert">
            <i class="bi bi-${icon} mt-1"></i>
            <div>${escapeHtml(message)}</div>
        </div>
    `;
}

document.addEventListener("DOMContentLoaded", () => {
    // ------------------------------------------------------------------
    // 1. No. of Students Modal
    // ------------------------------------------------------------------
    const studentsModalEl = document.getElementById("studentsCountModal");
    const studentsBody = document.getElementById("studentsCountBody");

    studentsModalEl.addEventListener("show.bs.modal", async () => {
        studentsBody.innerHTML = renderLoading("primary", "Loading student strength...");
        try {
            const response = await fetch("/api/students/summary");
            const data = await response.json();

            if (!data.breakdown || data.breakdown.length === 0) {
                studentsBody.innerHTML = renderAlert("warning", "No student data has been synced yet.");
                return;
            }

            const rowsHtml = data.breakdown.map(item => `
                <tr>
                    <td class="fw-semibold">${escapeHtml(item.class_name)}</td>
                    <td class="text-end">
                        <span class="badge bg-primary-subtle text-primary fs-6 px-3">${escapeHtml(item.count)}</span>
                    </td>
                </tr>
            `).join("");

            studentsBody.innerHTML = `
                <div class="text-center bg-primary-soft rounded-4 p-3 mb-4 border">
                    <div class="small text-muted fw-semibold text-uppercase">Total Students in School</div>
                    <div class="display-4 fw-bold text-primary mb-0">${escapeHtml(data.total)}</div>
                </div>
                <h6 class="fw-bold text-navy mb-2">Class / Group-wise Breakdown</h6>
                <div class="table-responsive rounded-3 border">
                    <table class="table table-hover mb-0 align-middle">
                        <thead class="table-light">
                            <tr>
                                <th>Class / Group</th>
                                <th class="text-end">No. of Students</th>
                            </tr>
                        </thead>
                        <tbody>${rowsHtml}</tbody>
                    </table>
                </div>
            `;
        } catch (err) {
            studentsBody.innerHTML = renderAlert("danger", "Could not load student counts. Please try again.");
        }
    });

    // ------------------------------------------------------------------
    // 2. No. of Teachers Modal
    // ------------------------------------------------------------------
    const teachersModalEl = document.getElementById("teachersCountModal");
    const teachersBody = document.getElementById("teachersCountBody");

    teachersModalEl.addEventListener("show.bs.modal", async () => {
        teachersBody.innerHTML = renderLoading("success", "Loading teachers directory...");
        try {
            const response = await fetch("/api/teachers");
            const data = await response.json();

            if (!data.teachers || data.teachers.length === 0) {
                teachersBody.innerHTML = renderAlert("warning", "No teacher data has been synced yet.");
                return;
            }

            const rowsHtml = data.teachers.map((t, index) => `
                <tr>
                    <td class="text-muted small">${index + 1}</td>
                    <td class="fw-semibold">${escapeHtml(t.teacher_name)}</td>
                    <td><span class="badge bg-light text-dark border">${escapeHtml(t.classes_teaching)}</span></td>
                    <td>${escapeHtml(t.subject_position)}</td>
                </tr>
            `).join("");

            teachersBody.innerHTML = `
                <div class="text-center bg-success-subtle rounded-4 p-3 mb-4 border border-success-subtle">
                    <div class="small text-success-emphasis fw-semibold text-uppercase">Total Teachers / Lecturers</div>
                    <div class="display-4 fw-bold text-success mb-0">${escapeHtml(data.total)}</div>
                </div>
                <div class="table-responsive rounded-3 border">
                    <table class="table table-striped table-hover mb-0 align-middle">
                        <thead class="table-light">
                            <tr>
                                <th>#</th>
                                <th>Name</th>
                                <th>Assigned Class</th>
                                <th>Position / Subject</th>
                            </tr>
                        </thead>
                        <tbody>${rowsHtml}</tbody>
                    </table>
                </div>
            `;
        } catch (err) {
            teachersBody.innerHTML = renderAlert("danger", "Could not load teacher list. Please try again.");
        }
    });

    // ------------------------------------------------------------------
    // 3. Get Student Details (Class + Roll No Lookup)
    // ------------------------------------------------------------------
    const studentForm = document.getElementById("studentSearchForm");
    const studentResult = document.getElementById("studentSearchResult");
    const studentLookupModalEl = document.getElementById("studentLookupModal");

    // Refresh class dropdown dynamically each time the modal opens
    studentLookupModalEl.addEventListener("show.bs.modal", async () => {
        try {
            const select = document.getElementById("studentClassSelect");
            const currentVal = select.value;
            const res = await fetch("/api/classes");
            const data = await res.json();
            if (data.classes && data.classes.length > 0) {
                select.innerHTML = `<option value="">-- Select Class --</option>` +
                    data.classes.map(cls =>
                        `<option value="${escapeHtml(cls)}">${escapeHtml(cls)}</option>`
                    ).join("");
                if (currentVal) select.value = currentVal;
            }
        } catch (_) {
            // Keep server-rendered options if request fails
        }
    });

    studentForm.addEventListener("submit", async (e) => {
        e.preventDefault();
        const className = document.getElementById("studentClassSelect").value.trim();
        const rollNo = document.getElementById("studentRollInput").value.trim();

        if (!className || !rollNo) {
            studentResult.innerHTML = renderAlert("warning", "Please select a Class and enter a Roll Number.");
            return;
        }

        studentResult.innerHTML = renderLoading("info", "Searching student record...");
        try {
            const params = new URLSearchParams({ class_name: className, roll_no: rollNo });
            const res = await fetch(`/api/students/search?${params.toString()}`);
            const data = await res.json();

            if (!res.ok) {
                studentResult.innerHTML = renderAlert("warning", data.error || "Invalid search input.");
                return;
            }

            if (!data.found) {
                studentResult.innerHTML = renderAlert("warning", data.message || "No matching student found.");
                return;
            }

            const cardsHtml = data.students.map(s => `
                <div class="result-card p-3 mb-3">
                    <div class="d-flex align-items-center justify-content-between mb-2">
                        <span class="badge bg-info text-white rounded-pill px-3 py-1">
                            ${escapeHtml(s.class_name)} &bull; Roll No. ${escapeHtml(s.roll_no)}
                        </span>
                    </div>
                    <h6 class="h5 fw-bold text-navy mb-2">${escapeHtml(s.student_name)}</h6>
                    <div class="result-row">
                        <span class="result-key">Class / Group</span>
                        <span class="result-val">${escapeHtml(s.class_name)}</span>
                    </div>
                    <div class="result-row">
                        <span class="result-key">Roll Number</span>
                        <span class="result-val">${escapeHtml(s.roll_no)}</span>
                    </div>
                    <div class="result-row">
                        <span class="result-key">Father's Name</span>
                        <span class="result-val">${escapeHtml(s.father_name)}</span>
                    </div>
                    <div class="result-row">
                        <span class="result-key">Mother's Name</span>
                        <span class="result-val">${escapeHtml(s.mother_name)}</span>
                    </div>
                    <div class="result-row">
                        <span class="result-key">Date of Birth</span>
                        <span class="result-val">${escapeHtml(s.dob)}</span>
                    </div>
                    <div class="result-row">
                        <span class="result-key">Aadhaar Number</span>
                        <span class="result-val font-monospace">${escapeHtml(s.aadhaar_no)}</span>
                    </div>
                </div>
            `).join("");

            const notice = data.students.length > 1
                ? `<div class="small text-muted mb-2"><i class="bi bi-info-circle me-1"></i>${data.students.length} records share Roll No. ${escapeHtml(rollNo)} in ${escapeHtml(className)}.</div>`
                : "";

            studentResult.innerHTML = notice + cardsHtml;
        } catch (err) {
            studentResult.innerHTML = renderAlert("danger", "Something went wrong while searching. Please try again.");
        }
    });

    // ------------------------------------------------------------------
    // 4. Get Teacher Details (Aadhaar or Name Fallback)
    // ------------------------------------------------------------------
    const teacherForm = document.getElementById("teacherSearchForm");
    const teacherResult = document.getElementById("teacherSearchResult");

    teacherForm.addEventListener("submit", async (e) => {
        e.preventDefault();
        const aadhaar = document.getElementById("teacherAadhaarInput").value.trim();
        const name = document.getElementById("teacherNameInput").value.trim();

        if (!aadhaar && !name) {
            teacherResult.innerHTML = renderAlert("warning", "Please enter an Aadhaar Number or a Teacher Name to search.");
            return;
        }

        teacherResult.innerHTML = renderLoading("warning", "Searching teacher record...");
        try {
            const params = new URLSearchParams();
            if (aadhaar) params.set("aadhaar", aadhaar);
            if (name) params.set("name", name);

            const res = await fetch(`/api/teachers/search?${params.toString()}`);
            const data = await res.json();

            if (!res.ok) {
                teacherResult.innerHTML = renderAlert("warning", data.error || "Invalid search input.");
                return;
            }

            if (!data.found) {
                teacherResult.innerHTML = renderAlert("warning", data.message || "No matching teacher found.");
                return;
            }

            teacherResult.innerHTML = data.teachers.map(t => `
                <div class="result-card p-3 mb-3">
                    <h6 class="h5 fw-bold text-navy mb-2">
                        <i class="bi bi-person-badge text-warning-emphasis me-1"></i>${escapeHtml(t.teacher_name)}
                    </h6>
                    <div class="result-row">
                        <span class="result-key">Experience</span>
                        <span class="result-val">${escapeHtml(t.experience)}</span>
                    </div>
                    <div class="result-row">
                        <span class="result-key">Classes Teaching</span>
                        <span class="result-val">${escapeHtml(t.classes_teaching)}</span>
                    </div>
                    <div class="result-row">
                        <span class="result-key">Subject / Position</span>
                        <span class="result-val">${escapeHtml(t.subject_position)}</span>
                    </div>
                </div>
            `).join("");
        } catch (err) {
            teacherResult.innerHTML = renderAlert("danger", "Could not search teacher records right now.");
        }
    });

    // ------------------------------------------------------------------
    // 5. Get Principal Details Modal
    // ------------------------------------------------------------------
    const principalModalEl = document.getElementById("principalModal");
    const principalBody = document.getElementById("principalModalBody");

    principalModalEl.addEventListener("show.bs.modal", async () => {
        principalBody.innerHTML = renderLoading("danger", "Loading principal profile...");
        try {
            const res = await fetch("/api/principal");
            const p = await res.json();

            const phoneHtml = p.principal_phone && p.principal_phone !== "Not provided"
                ? `<a href="tel:${escapeHtml(p.principal_phone)}" class="text-decoration-none fw-semibold">${escapeHtml(p.principal_phone)}</a>`
                : "Not provided";

            const emailHtml = p.email && p.email !== "Not provided"
                ? `<a href="mailto:${escapeHtml(p.email)}" class="text-decoration-none fw-semibold">${escapeHtml(p.email)}</a>`
                : "Not provided";

            principalBody.innerHTML = `
                <div class="text-center mb-3">
                    <div class="school-emblem mx-auto mb-2">
                        <i class="bi bi-person-check-fill"></i>
                    </div>
                    <h6 class="h5 fw-bold text-navy mb-0">${escapeHtml(p.principal_name)}</h6>
                    <div class="text-muted small">Principal / Headmaster</div>
                </div>
                <div class="result-card p-3">
                    <div class="result-row">
                        <span class="result-key">School Name</span>
                        <span class="result-val">${escapeHtml(p.school_name)}</span>
                    </div>
                    <div class="result-row">
                        <span class="result-key">District / Address</span>
                        <span class="result-val">${escapeHtml(p.district)}</span>
                    </div>
                    <div class="result-row">
                        <span class="result-key">UDISE Code</span>
                        <span class="result-val font-monospace">${escapeHtml(p.udise_code)}</span>
                    </div>
                    <div class="result-row">
                        <span class="result-key">Contact Number</span>
                        <span class="result-val">${phoneHtml}</span>
                    </div>
                    <div class="result-row">
                        <span class="result-key">Email ID</span>
                        <span class="result-val">${emailHtml}</span>
                    </div>
                    <div class="result-row">
                        <span class="result-key">Qualification / Exp.</span>
                        <span class="result-val">${escapeHtml(p.principal_qualification)}</span>
                    </div>
                </div>
            `;
        } catch (err) {
            principalBody.innerHTML = renderAlert("danger", "Could not load principal details.");
        }
    });
});
