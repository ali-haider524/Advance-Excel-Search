// ExcelSearch Pro - Professional Offline-Compatible JavaScript
class ExcelSearchPro {
  constructor() {
    this.files = new Map();
    this.fileCounter = 0;
    this.currentResults = [];
    this.settings = {
      resultsPerPage: 100,
      theme: "light",
      autoSearch: false,
      highlightAll: true,
    };

    this.initializeEventListeners();
    this.setupDragAndDrop();
    this.loadSettings();
    this.loadFilesFromStorage(); // Load saved files
    this.updateStatus("Ready");

    console.log("ExcelSearch Pro v2.0 initialized successfully");
  }

  initializeEventListeners() {
    // File upload events
    document.getElementById("excelFile").addEventListener("change", (e) => {
      this.handleFileUpload(e);
    });

    document.getElementById("fileUploadZone").addEventListener("click", (e) => {
      if (
        e.target === e.currentTarget ||
        e.target.classList.contains("upload-content") ||
        e.target.classList.contains("upload-link")
      ) {
        document.getElementById("excelFile").click();
      }
    });

    document.getElementById("multipleFiles").addEventListener("change", (e) => {
      this.toggleMultipleFiles(e.target.checked);
    });

    document.getElementById("clearAllFiles").addEventListener("click", () => {
      this.clearAllFiles();
    });

    // Search functionality
    document.getElementById("searchBtn").addEventListener("click", () => {
      this.performSearch();
    });

    document.getElementById("clearBtn").addEventListener("click", () => {
      this.clearResults();
    });

    document.getElementById("searchInput").addEventListener("keypress", (e) => {
      if (e.key === "Enter") {
        this.performSearch();
      }
    });

    // Modal handlers
    document.getElementById("helpBtn").addEventListener("click", () => {
      this.showModal("helpModal");
    });

    document.getElementById("settingsBtn").addEventListener("click", () => {
      this.showModal("settingsModal");
    });

    document.getElementById("closeHelp").addEventListener("click", () => {
      this.hideModal("helpModal");
    });

    document.getElementById("closeSettings").addEventListener("click", () => {
      this.hideModal("settingsModal");
    });

    // Settings handlers
    document
      .getElementById("resultsPerPage")
      .addEventListener("change", (e) => {
        this.settings.resultsPerPage = parseInt(e.target.value);
        this.saveSettings();
      });

    document.getElementById("themeSelect").addEventListener("change", (e) => {
      this.settings.theme = e.target.value;
      this.saveSettings();
      this.applyTheme();
    });

    // Keyboard shortcuts
    document.addEventListener("keydown", (e) => {
      if (e.ctrlKey && e.key === "f") {
        e.preventDefault();
        document.getElementById("searchInput").focus();
      }
      if (e.key === "Escape") {
        this.clearResults();
        this.hideAllModals();
      }
    });

    // Click outside modal to close
    document.addEventListener("click", (e) => {
      if (e.target.classList.contains("modal")) {
        this.hideModal(e.target.id);
      }
    });
  }

  setupDragAndDrop() {
    const uploadZone = document.getElementById("fileUploadZone");

    ["dragenter", "dragover", "dragleave", "drop"].forEach((eventName) => {
      uploadZone.addEventListener(eventName, this.preventDefaults, false);
    });

    ["dragenter", "dragover"].forEach((eventName) => {
      uploadZone.addEventListener(
        eventName,
        () => {
          uploadZone.classList.add("dragover");
        },
        false,
      );
    });

    ["dragleave", "drop"].forEach((eventName) => {
      uploadZone.addEventListener(
        eventName,
        () => {
          uploadZone.classList.remove("dragover");
        },
        false,
      );
    });

    uploadZone.addEventListener(
      "drop",
      (e) => {
        const files = Array.from(e.dataTransfer.files);
        const excelFiles = files.filter((file) =>
          file.name.match(/\.(xlsx|xls)$/i),
        );

        if (excelFiles.length > 0) {
          this.processMultipleFiles(excelFiles);
        } else {
          this.showToast("Please drop Excel files (.xlsx, .xls)", "warning");
        }
      },
      false,
    );
  }

  preventDefaults(e) {
    e.preventDefault();
    e.stopPropagation();
  }

  toggleMultipleFiles(allowMultiple) {
    const fileInput = document.getElementById("excelFile");
    fileInput.multiple = allowMultiple;

    if (!allowMultiple && this.files.size > 1) {
      const firstFile = this.files.entries().next().value;
      this.files.clear();
      if (firstFile) {
        this.files.set(firstFile[0], firstFile[1]);
      }
      this.updateUI();
    }
  }

  handleFileUpload(event) {
    const files = Array.from(event.target.files);
    const allowMultiple = document.getElementById("multipleFiles").checked;

    if (!files.length) return;

    if (!allowMultiple) {
      this.files.clear();
    }

    this.updateStatus("Processing files...");
    this.showLoading(true);
    this.processMultipleFiles(files);
  }

  async processMultipleFiles(files) {
    let processedCount = 0;
    let errorCount = 0;

    for (const file of files) {
      try {
        await this.processIndividualFile(file);
        processedCount++;
      } catch (error) {
        console.error(`Error processing ${file.name}:`, error);
        errorCount++;
        this.addFileError(file, error.message);
      }
    }

    this.showLoading(false);
    this.updateUI();
    this.saveFilesToStorage(); // Save files after processing

    if (processedCount > 0) {
      const message =
        `Successfully loaded ${processedCount} file${processedCount !== 1 ? "s" : ""}` +
        (errorCount > 0 ? ` (${errorCount} failed)` : "");
      this.showToast(message, "success");
      this.updateStatus("Ready");
    } else {
      this.showToast("No files could be processed", "error");
      this.updateStatus("Error");
    }

    document.getElementById("excelFile").value = "";
  }

  processIndividualFile(file) {
    return new Promise((resolve, reject) => {
      const validTypes = [
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "application/vnd.ms-excel",
      ];

      if (
        !validTypes.includes(file.type) &&
        !file.name.match(/\.(xlsx|xls)$/i)
      ) {
        reject(new Error("Invalid file type"));
        return;
      }

      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          if (typeof XLSX === "undefined") {
            reject(new Error("Excel processing library not available"));
            return;
          }

          const workbook = XLSX.read(e.target.result, { type: "array" });
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];

          const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

          if (jsonData.length === 0) {
            reject(new Error("File appears to be empty"));
            return;
          }

          const headers = jsonData[0] || [];
          const data = jsonData
            .slice(1)
            .filter((row) =>
              row.some(
                (cell) => cell !== undefined && cell !== null && cell !== "",
              ),
            );

          const fileId = `file_${++this.fileCounter}`;
          this.files.set(fileId, {
            id: fileId,
            name: file.name,
            size: file.size,
            headers: headers,
            data: data,
            uploadTime: new Date(),
            status: "loaded",
          });

          resolve();
        } catch (error) {
          reject(error);
        }
      };

      reader.onerror = () => reject(new Error("Failed to read file"));
      reader.readAsArrayBuffer(file);
    });
  }

  addFileError(file, errorMessage) {
    const fileId = `file_${++this.fileCounter}`;
    this.files.set(fileId, {
      id: fileId,
      name: file.name,
      size: file.size,
      headers: [],
      data: [],
      uploadTime: new Date(),
      status: "error",
      error: errorMessage,
    });
  }

  updateUI() {
    this.updateFilesDisplay();
    this.updateFileSelector();
    this.updateStatistics();
    this.toggleSearchPanel();
    this.toggleEmptyState();
  }

  updateFilesDisplay() {
    const filesList = document.getElementById("filesList");
    const filesSection = document.getElementById("filesSection");

    if (this.files.size === 0) {
      filesSection.style.display = "none";
      return;
    }

    filesSection.style.display = "block";

    let html = "";
    this.files.forEach((fileData) => {
      const statusClass =
        fileData.status === "loaded" ? "status-loaded" : "status-error";
      const statusText = fileData.status === "loaded" ? "Loaded" : "Error";
      const statusIcon = fileData.status === "loaded" ? "✅" : "❌";

      html += `
                <div class="file-item" data-file-id="${fileData.id}">
                    <div class="file-item-header">
                        <div class="file-name">
                            ${statusIcon} ${this.escapeHtml(fileData.name)}
                        </div>
                        <button class="delete-file-btn" onclick="excelSearchPro.deleteFile('${fileData.id}')">
                            🗑️
                        </button>
                    </div>
                    <div class="file-stats">
                        ${
                          fileData.status === "loaded"
                            ? `${fileData.data.length.toLocaleString()} rows • ${fileData.headers.length} columns`
                            : fileData.error
                        }
                        • ${this.formatFileSize(fileData.size)}
                    </div>
                    <div class="file-status ${statusClass}">
                        ${statusText}
                    </div>
                </div>
            `;
    });

    filesList.innerHTML = html;
  }

  updateFileSelector() {
    const selector = document.getElementById("fileSelector");
    selector.innerHTML = '<option value="all">All Files</option>';

    this.files.forEach((fileData) => {
      if (fileData.status === "loaded") {
        selector.innerHTML += `
                    <option value="${fileData.id}">${this.escapeHtml(fileData.name)}</option>
                `;
      }
    });
  }

  updateStatistics() {
    const totalRows = Array.from(this.files.values())
      .filter((f) => f.status === "loaded")
      .reduce((sum, f) => sum + f.data.length, 0);

    const totalFiles = Array.from(this.files.values()).filter(
      (f) => f.status === "loaded",
    ).length;

    document.getElementById("totalRows").textContent =
      totalRows.toLocaleString();
    document.getElementById("totalFiles").textContent = totalFiles;
    document.getElementById("fileCount").textContent = totalFiles;
  }

  toggleSearchPanel() {
    const searchPanel = document.getElementById("searchPanel");
    const hasLoadedFiles = Array.from(this.files.values()).some(
      (f) => f.status === "loaded",
    );

    searchPanel.style.display = hasLoadedFiles ? "block" : "none";

    if (hasLoadedFiles) {
      setTimeout(() => {
        document.getElementById("searchInput").focus();
      }, 100);
    }
  }

  toggleEmptyState() {
    const emptyState = document.getElementById("emptyState");
    const resultsContainer = document.getElementById("resultsContainer");
    const hasFiles = this.files.size > 0;

    emptyState.style.display = hasFiles ? "none" : "flex";

    if (!hasFiles) {
      resultsContainer.style.display = "none";
    }
  }

  deleteFile(fileId) {
    if (this.files.has(fileId)) {
      const fileName = this.files.get(fileId).name;
      this.files.delete(fileId);
      this.updateUI();
      this.saveFilesToStorage(); // Save after deletion
      this.showToast(`Deleted ${fileName}`, "success");

      if (this.files.size === 0) {
        this.clearResults();
        this.updateStatus("Ready");
      }
    }
  }

  clearAllFiles() {
    if (this.files.size === 0) return;

    if (
      confirm(`Are you sure you want to delete all ${this.files.size} files?`)
    ) {
      const count = this.files.size;
      this.files.clear();
      this.updateUI();
      this.clearResults();
      this.clearStoredFiles(); // Clear from storage
      this.updateStatus("Ready");
      this.showToast(`Cleared ${count} files`, "success");
    }
  }

  performSearch() {
    const searchTerm = document.getElementById("searchInput").value.trim();

    if (!searchTerm) {
      this.showToast("Please enter a search keyword", "warning");
      return;
    }

    const hasLoadedFiles = Array.from(this.files.values()).some(
      (f) => f.status === "loaded",
    );
    if (!hasLoadedFiles) {
      this.showToast("Please upload Excel files first", "warning");
      return;
    }

    const selectedFile = document.getElementById("fileSelector").value;
    const caseSensitive = document.getElementById("caseSensitive").checked;
    const exactMatch = document.getElementById("exactMatch").checked;

    this.updateStatus("Searching...");
    this.showLoading(true);

    setTimeout(() => {
      try {
        const results = this.searchInFiles(
          searchTerm,
          selectedFile,
          caseSensitive,
          exactMatch,
        );
        this.displayResults(results, searchTerm, caseSensitive);
        this.updateStatus(`Found ${results.length} results`);
        this.showLoading(false);
      } catch (error) {
        console.error("Search error:", error);
        this.showToast("Search failed: " + error.message, "error");
        this.updateStatus("Search failed");
        this.showLoading(false);
      }
    }, 100);
  }

  searchInFiles(searchTerm, selectedFile, caseSensitive, exactMatch) {
    const results = [];
    const searchValue = caseSensitive ? searchTerm : searchTerm.toLowerCase();

    const filesToSearch =
      selectedFile === "all"
        ? Array.from(this.files.values()).filter((f) => f.status === "loaded")
        : [this.files.get(selectedFile)].filter(
            (f) => f && f.status === "loaded",
          );

    filesToSearch.forEach((fileData) => {
      fileData.data.forEach((row, rowIndex) => {
        let matchFound = false;
        const matchingCells = [];

        row.forEach((cell, cellIndex) => {
          if (cell === undefined || cell === null) return;

          const cellValue = caseSensitive
            ? String(cell)
            : String(cell).toLowerCase();

          let isMatch = false;
          if (exactMatch) {
            isMatch = cellValue === searchValue;
          } else {
            isMatch = cellValue.includes(searchValue);
          }

          if (isMatch) {
            matchFound = true;
            matchingCells.push(cellIndex);
          }
        });

        if (matchFound) {
          results.push({
            fileId: fileData.id,
            fileName: fileData.name,
            headers: fileData.headers,
            rowIndex: rowIndex,
            data: row,
            matchingCells: matchingCells,
          });
        }
      });
    });

    this.currentResults = results;
    return results;
  }

  displayResults(results, searchTerm, caseSensitive) {
    const resultsContainer = document.getElementById("resultsContainer");
    const emptyState = document.getElementById("emptyState");
    const resultsTable = document.getElementById("resultsTable");
    const resultCount = document.getElementById("resultCount");

    emptyState.style.display = "none";

    if (results.length === 0) {
      resultsContainer.style.display = "block";
      resultsTable.innerHTML = `
                <div class="no-results">
                    <div class="icon">🔍</div>
                    <h3>No results found</h3>
                    <p>No matches found for "<strong>${this.escapeHtml(searchTerm)}</strong>"</p>
                    <p>Try different keywords or adjust your search options</p>
                </div>
            `;
      return;
    }

    resultsContainer.style.display = "block";

    const fileCount = new Set(results.map((r) => r.fileId)).size;
    resultCount.textContent = `${results.length.toLocaleString()} results across ${fileCount} file${fileCount !== 1 ? "s" : ""}`;

    const resultsByFile = new Map();
    results.forEach((result) => {
      if (!resultsByFile.has(result.fileId)) {
        resultsByFile.set(result.fileId, []);
      }
      resultsByFile.get(result.fileId).push(result);
    });

    let tableHTML = "";

    resultsByFile.forEach((fileResults, fileId) => {
      const fileName = fileResults[0].fileName;
      const headers = fileResults[0].headers;
      const displayResults = fileResults.slice(0, this.settings.resultsPerPage);

      tableHTML += `
                <div class="file-results-section">
                    <div class="file-results-header">
                        📊 ${this.escapeHtml(fileName)} (${fileResults.length.toLocaleString()} matches)
                    </div>
                    <div class="results-table edit-mode" id="table-${fileId}">
                        <table>
                            <thead>
                                <tr>
                                    <th>Row</th>
                                    ${headers.map((header) => `<th>${this.escapeHtml(header || "Column")}</th>`).join("")}
                                    <th class="edit-column">Actions</th>
                                </tr>
                            </thead>
                            <tbody>
            `;

      displayResults.forEach((result) => {
        tableHTML += `<tr data-file-id="${fileId}" data-row-index="${result.rowIndex}">`;
        tableHTML += `<td><strong>${(result.rowIndex + 2).toLocaleString()}</strong></td>`;

        result.data.forEach((cell, cellIndex) => {
          let cellContent =
            cell === undefined || cell === null ? "" : String(cell);
          const originalValue = this.escapeHtml(cellContent);

          tableHTML += `<td class="editable-cell editing" contenteditable="true" data-cell-index="${cellIndex}" data-original="${originalValue}">${originalValue}</td>`;
        });

        const emptyCells = headers.length - result.data.length;
        for (let i = 0; i < emptyCells; i++) {
          tableHTML += `<td class="editable-cell editing" contenteditable="true" data-cell-index="${result.data.length + i}" data-original=""></td>`;
        }

        tableHTML += `<td class="edit-column">
                        <button class="action-icon-btn save-row-btn" onclick="excelSearchPro.saveRow('${fileId}', ${result.rowIndex})" title="Save Row">💾</button>
                        <button class="action-icon-btn delete-row-btn" onclick="excelSearchPro.deleteRow('${fileId}', ${result.rowIndex})" title="Delete Row">🗑️</button>
                    </td>`;

        tableHTML += `<td class="edit-column" style="display:none;">
                        <button class="action-icon-btn save-row-btn" onclick="excelSearchPro.saveRow('${fileId}', ${result.rowIndex})" title="Save Row">�</button>
                        <button class="action-icon-btn delete-row-btn" onclick="excelSearchPro.deleteRow('${fileId}', ${result.rowIndex})" title="Delete Row">🗑️</button>
                    </td>`;

        tableHTML += `</tr>`;
      });

      if (fileResults.length > this.settings.resultsPerPage) {
        tableHTML += `
                    <tr>
                        <td colspan="${headers.length + 2}" style="text-align: center; padding: 20px; color: var(--gray-600); font-style: italic;">
                            Showing first ${this.settings.resultsPerPage.toLocaleString()} results. 
                            ${(fileResults.length - this.settings.resultsPerPage).toLocaleString()} more results available.
                        </td>
                    </tr>
                `;
      }

      tableHTML += `
                            </tbody>
                        </table>
                    </div>
                    <div class="table-actions" style="display:flex;" id="actions-${fileId}">
                        <button class="action-btn" onclick="excelSearchPro.addNewRow('${fileId}')">
                            <span class="btn-icon">➕</span> Add New Row
                        </button>
                        <button class="action-btn" onclick="excelSearchPro.saveChanges('${fileId}')">
                            <span class="btn-icon">💾</span> Save Changes
                        </button>
                        <button class="action-btn" onclick="excelSearchPro.downloadModified('${fileId}')">
                            <span class="btn-icon">📥</span> Download Modified
                        </button>
                    </div>
                </div>
            `;
    });

    resultsTable.innerHTML = tableHTML;
  }

  highlightText(text, searchTerm, caseSensitive) {
    if (!text || !searchTerm) return this.escapeHtml(text);

    const escapedText = this.escapeHtml(text);
    const flags = caseSensitive ? "g" : "gi";
    const escapedSearchTerm = searchTerm.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

    try {
      const regex = new RegExp(`(${escapedSearchTerm})`, flags);
      return escapedText.replace(regex, '<span class="highlight">$1</span>');
    } catch (error) {
      return escapedText;
    }
  }

  clearResults() {
    document.getElementById("searchInput").value = "";
    document.getElementById("resultsContainer").style.display = "none";
    this.currentResults = [];
    this.toggleEmptyState();
    this.updateStatus("Ready");

    setTimeout(() => {
      document.getElementById("searchInput").focus();
    }, 100);
  }

  showLoading(show) {
    document.getElementById("loadingIndicator").style.display = show
      ? "flex"
      : "none";
    if (show) {
      document.getElementById("emptyState").style.display = "none";
      document.getElementById("resultsContainer").style.display = "none";
    }
  }

  updateStatus(status) {
    const statusText = document
      .getElementById("statusIndicator")
      .querySelector(".status-text");
    if (statusText) {
      statusText.textContent = status;
    }
  }

  showToast(message, type = "info") {
    const container = document.getElementById("toastContainer");
    const toast = document.createElement("div");
    toast.className = `toast ${type}`;

    const icons = {
      success: "✅",
      error: "❌",
      warning: "⚠️",
      info: "ℹ️",
    };

    toast.innerHTML = `
            <div class="toast-content">
                <span class="toast-icon">${icons[type] || icons.info}</span>
                <span class="toast-message">${this.escapeHtml(message)}</span>
            </div>
        `;

    container.appendChild(toast);

    setTimeout(() => {
      if (toast.parentNode) {
        toast.parentNode.removeChild(toast);
      }
    }, 4000);
  }

  showModal(modalId) {
    const modal = document.getElementById(modalId);
    modal.classList.add("show");
  }

  hideModal(modalId) {
    const modal = document.getElementById(modalId);
    modal.classList.remove("show");
  }

  hideAllModals() {
    const modals = document.querySelectorAll(".modal");
    modals.forEach((modal) => {
      modal.classList.remove("show");
    });
  }

  loadSettings() {
    try {
      const saved = localStorage.getItem("excelSearchProSettings");
      if (saved) {
        this.settings = { ...this.settings, ...JSON.parse(saved) };
        document.getElementById("resultsPerPage").value =
          this.settings.resultsPerPage;
        document.getElementById("themeSelect").value = this.settings.theme;
        this.applyTheme();
      }
    } catch (error) {
      console.warn("Failed to load settings:", error);
    }
  }

  saveSettings() {
    try {
      localStorage.setItem(
        "excelSearchProSettings",
        JSON.stringify(this.settings),
      );
    } catch (error) {
      console.warn("Failed to save settings:", error);
    }
  }

  saveFilesToStorage() {
    try {
      const filesToSave = [];
      this.files.forEach((fileData) => {
        filesToSave.push({
          id: fileData.id,
          name: fileData.name,
          size: fileData.size,
          headers: fileData.headers,
          data: fileData.data,
          uploadTime: fileData.uploadTime,
          status: fileData.status,
          error: fileData.error,
        });
      });

      localStorage.setItem("excelSearchProFiles", JSON.stringify(filesToSave));
      localStorage.setItem(
        "excelSearchProFileCounter",
        this.fileCounter.toString(),
      );
    } catch (error) {
      console.warn("Failed to save files to storage:", error);
      // If storage is full, try to clear old data
      if (error.name === "QuotaExceededError") {
        this.showToast("Storage full. Please clear some files.", "warning");
      }
    }
  }

  loadFilesFromStorage() {
    try {
      const savedFiles = localStorage.getItem("excelSearchProFiles");
      const savedCounter = localStorage.getItem("excelSearchProFileCounter");

      if (savedFiles) {
        const filesArray = JSON.parse(savedFiles);
        filesArray.forEach((fileData) => {
          this.files.set(fileData.id, {
            ...fileData,
            uploadTime: new Date(fileData.uploadTime),
          });
        });

        if (savedCounter) {
          this.fileCounter = parseInt(savedCounter);
        }

        if (this.files.size > 0) {
          this.updateUI();
          this.showToast(
            `Restored ${this.files.size} file(s) from previous session`,
            "success",
          );
        }
      }
    } catch (error) {
      console.warn("Failed to load files from storage:", error);
    }
  }

  clearStoredFiles() {
    try {
      localStorage.removeItem("excelSearchProFiles");
      localStorage.removeItem("excelSearchProFileCounter");
    } catch (error) {
      console.warn("Failed to clear stored files:", error);
    }
  }

  applyTheme() {
    if (this.settings.theme === "dark") {
      document.body.classList.add("dark-theme");
    } else {
      document.body.classList.remove("dark-theme");
    }
  }

  formatFileSize(bytes) {
    if (bytes === 0) return "0 Bytes";
    const k = 1024;
    const sizes = ["Bytes", "KB", "MB", "GB"];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + " " + sizes[i];
  }

  toggleEditMode(fileId) {
    const table = document.getElementById(`table-${fileId}`);
    const actions = document.getElementById(`actions-${fileId}`);
    const editBtn = document.getElementById(`edit-btn-${fileId}`);

    if (!table || !actions || !editBtn) return;

    const isEditMode = table.classList.contains("edit-mode");

    if (isEditMode) {
      table.classList.remove("edit-mode");
      table.querySelectorAll(".editable-cell").forEach((cell) => {
        cell.contentEditable = "false";
        cell.classList.remove("editing");
      });
      table
        .querySelectorAll(".edit-column")
        .forEach((col) => (col.style.display = "none"));
      actions.style.display = "none";
      editBtn.innerHTML = '<span class="btn-icon">✏️</span> Edit Mode';
      editBtn.classList.remove("active");
    } else {
      table.classList.add("edit-mode");
      table.querySelectorAll(".editable-cell").forEach((cell) => {
        cell.contentEditable = "true";
        cell.classList.add("editing");
        // Remove highlight spans for editing
        const originalText =
          cell.getAttribute("data-original") || cell.textContent;
        cell.textContent = originalText;
      });
      table
        .querySelectorAll(".edit-column")
        .forEach((col) => (col.style.display = "table-cell"));
      actions.style.display = "flex";
      editBtn.innerHTML = '<span class="btn-icon">👁️</span> View Mode';
      editBtn.classList.add("active");
    }
  }

  saveRow(fileId, rowIndex) {
    const fileData = this.files.get(fileId);
    if (!fileData) return;

    const row = document.querySelector(
      `tr[data-file-id="${fileId}"][data-row-index="${rowIndex}"]`,
    );
    if (!row) return;

    const cells = row.querySelectorAll(".editable-cell");

    const newData = Array.from(cells).map((cell) => {
      const text = cell.textContent.trim();
      // Try to convert to number if possible
      const num = parseFloat(text);
      return text === "" ? "" : isNaN(num) ? text : num;
    });

    fileData.data[rowIndex] = newData;
    this.saveFilesToStorage(); // Save changes
    this.showToast(`Row ${rowIndex + 2} saved successfully`, "success");
  }

  deleteRow(fileId, rowIndex) {
    if (!confirm("Are you sure you want to delete this row?")) return;

    const fileData = this.files.get(fileId);
    if (!fileData) return;

    fileData.data.splice(rowIndex, 1);
    this.saveFilesToStorage(); // Save changes
    this.performSearch();
    this.showToast("Row deleted successfully", "success");
  }

  addNewRow(fileId) {
    const fileData = this.files.get(fileId);
    if (!fileData) return;

    const newRow = new Array(fileData.headers.length).fill("");
    fileData.data.push(newRow);
    this.saveFilesToStorage(); // Save changes
    this.performSearch();
    this.showToast("New row added", "success");
  }

  saveChanges(fileId) {
    const fileData = this.files.get(fileId);
    if (!fileData) return;

    const rows = document.querySelectorAll(`tr[data-file-id="${fileId}"]`);
    rows.forEach((row) => {
      const rowIndex = parseInt(row.dataset.rowIndex);
      const cells = row.querySelectorAll(".editable-cell");

      const newData = Array.from(cells).map((cell) => {
        const text = cell.textContent.trim();
        const num = parseFloat(text);
        return isNaN(num) ? text : num;
      });

      fileData.data[rowIndex] = newData;
    });

    this.saveFilesToStorage(); // Save all changes
    this.showToast(`All changes saved for ${fileData.name}`, "success");
  }

  downloadModified(fileId) {
    const fileData = this.files.get(fileId);
    if (!fileData) return;

    try {
      if (typeof XLSX === "undefined") {
        this.showToast("Excel library not available", "error");
        return;
      }

      const wb = XLSX.utils.book_new();
      const wsData = [fileData.headers, ...fileData.data];
      const ws = XLSX.utils.aoa_to_sheet(wsData);
      XLSX.utils.book_append_sheet(wb, ws, "Modified Data");

      const originalName = fileData.name.replace(/\.[^/.]+$/, "");
      const timestamp = new Date().toISOString().slice(0, 10);
      const filename = `${originalName}_modified_${timestamp}.xlsx`;

      XLSX.writeFile(wb, filename);
      this.showToast(`Downloaded: ${filename}`, "success");
    } catch (error) {
      console.error("Download error:", error);
      this.showToast("Failed to download file: " + error.message, "error");
    }
  }

  escapeHtml(text) {
    const div = document.createElement("div");
    div.textContent = text;
    return div.innerHTML;
  }
}

// Sample Data Generators
function downloadSampleExcel() {
  try {
    if (typeof XLSX === "undefined") {
      alert("Sample download requires internet connection.");
      return;
    }

    const sampleData = [
      ["Employee ID", "Name", "Age", "City", "Department", "Salary"],
      ["EMP001", "John Doe", 30, "New York", "Engineering", 75000],
      ["EMP002", "Jane Smith", 25, "Los Angeles", "Marketing", 65000],
      ["EMP003", "Mike Johnson", 35, "Chicago", "Sales", 70000],
      ["EMP004", "Sarah Wilson", 28, "Houston", "Engineering", 80000],
      ["EMP005", "David Brown", 32, "Phoenix", "Marketing", 68000],
    ];

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(sampleData);
    XLSX.utils.book_append_sheet(wb, ws, "Employee Data");
    XLSX.writeFile(wb, "sample_employees.xlsx");

    excelSearchPro.showToast("Sample employee data downloaded", "success");
  } catch (error) {
    excelSearchPro.showToast("Download failed: " + error.message, "error");
  }
}

function downloadSampleExcel2() {
  try {
    if (typeof XLSX === "undefined") {
      alert("Sample download requires internet connection.");
      return;
    }

    const sampleData = [
      ["Product ID", "Product Name", "Category", "Price", "Stock", "Supplier"],
      ["PRD001", 'Laptop Pro 15"', "Electronics", 999.99, 50, "TechCorp Inc"],
      ["PRD002", "Wireless Mouse", "Electronics", 29.99, 200, "TechCorp Inc"],
      ["PRD003", "Office Chair", "Furniture", 199.99, 25, "FurniCorp Ltd"],
      ["PRD004", "4K Monitor", "Electronics", 299.99, 75, "TechCorp Inc"],
      [
        "PRD005",
        "Mechanical Keyboard",
        "Electronics",
        79.99,
        150,
        "TechCorp Inc",
      ],
    ];

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(sampleData);
    XLSX.utils.book_append_sheet(wb, ws, "Product Data");
    XLSX.writeFile(wb, "sample_products.xlsx");

    excelSearchPro.showToast("Sample product data downloaded", "success");
  } catch (error) {
    excelSearchPro.showToast("Download failed: " + error.message, "error");
  }
}

// Global instance
let excelSearchPro;

// Initialize when DOM is loaded
document.addEventListener("DOMContentLoaded", () => {
  excelSearchPro = new ExcelSearchPro();
  console.log("ExcelSearch Pro v2.0 - Professional Excel Search Platform");
});
