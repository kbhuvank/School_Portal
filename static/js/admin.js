/* ==========================================================================
   admin.js — Admin Upload UX & Safety Confirmations
   ========================================================================== */

document.addEventListener("DOMContentLoaded", () => {
    const fileInput = document.getElementById("excelFilesInput");
    const listBox = document.getElementById("selectedFilesList");
    const uploadForm = document.getElementById("uploadForm");
    const uploadBtn = document.getElementById("uploadBtn");
    const dropzone = document.getElementById("dropzone");

    function updateFilePreview() {
        if (!fileInput || !listBox) return;
        const files = Array.from(fileInput.files || []);
        if (files.length === 0) {
            listBox.innerHTML = "";
            return;
        }
        const names = files.map(f => {
            const kb = (f.size / 1024).toFixed(1);
            const li = document.createElement("li");
            li.textContent = `${f.name} (${kb} KB)`;
            return li.outerHTML;
        }).join("");
        listBox.innerHTML = `<strong>${files.length} file(s) selected:</strong><ul class="mb-0 mt-1">${names}</ul>`;
    }

    if (fileInput) {
        fileInput.addEventListener("change", updateFilePreview);
    }

    // Visual drag-and-drop highlight
    if (dropzone && fileInput) {
        ["dragenter", "dragover"].forEach(evt => {
            dropzone.addEventListener(evt, e => {
                e.preventDefault();
                dropzone.classList.add("dragover");
            });
        });
        ["dragleave", "drop"].forEach(evt => {
            dropzone.addEventListener(evt, e => {
                e.preventDefault();
                dropzone.classList.remove("dragover");
            });
        });
        dropzone.addEventListener("drop", e => {
            if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {
                fileInput.files = e.dataTransfer.files;
                updateFilePreview();
            }
        });
    }

    // Disable button while syncing to prevent double submission
    if (uploadForm && uploadBtn) {
        uploadForm.addEventListener("submit", () => {
            uploadBtn.disabled = true;
            uploadBtn.innerHTML = `<span class="spinner-border spinner-border-sm me-2"></span>Uploading &amp; Syncing...`;
        });
    }

    // Confirm before deleting an uploaded Excel file
    document.querySelectorAll(".delete-file-form").forEach(form => {
        form.addEventListener("submit", e => {
            const filename = form.querySelector('input[name="filename"]')?.value || "this file";
            if (!window.confirm(`Delete "${filename}" and re-sync the database?`)) {
                e.preventDefault();
            }
        });
    });
});
