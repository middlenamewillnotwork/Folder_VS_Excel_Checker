// Global State
let pdfMap = new Map();
let excelMap = new Map();
let currentMissingFiles = [];
let currentExtraFiles = [];
let folderFileExtension = null;
let allResults = { missing: [], extra: [] };

// Utility: Normalize Names
const normalizeName = (name) => name.toLowerCase().trim();

// Theme Toggle
const darkModeToggle = document.getElementById('darkModeToggle');
const htmlElement = document.documentElement;

darkModeToggle.addEventListener('click', () => {
    htmlElement.classList.toggle('dark-mode');
    localStorage.setItem('darkMode', htmlElement.classList.contains('dark-mode'));
});

// Load saved theme preference
if (localStorage.getItem('darkMode') === 'true') {
    htmlElement.classList.add('dark-mode');
}

// Reset Button
document.getElementById('resetButton').addEventListener('click', () => {
    location.reload();
});

// Message Box
const showMessage = (title, body) => {
    document.getElementById('messageTitle').textContent = title;
    document.getElementById('messageBody').textContent = body;
    document.getElementById('messageBox').style.display = 'flex';
    document.getElementById('messageBox').classList.add('show');
};

const hideMessage = (event) => {
    if (event && event.target !== document.getElementById('messageBox')) return;
    document.getElementById('messageBox').style.display = 'none';
};

// Loading Spinner
const showLoading = () => {
    document.getElementById('loadingSpinner').style.display = 'flex';
};

const hideLoading = () => {
    document.getElementById('loadingSpinner').style.display = 'none';
};

// Update Stats
const updateStats = () => {
    document.getElementById('statFiles').querySelector('.stat-value').textContent = pdfMap.size;
    document.getElementById('statExcel').querySelector('.stat-value').textContent = excelMap.size;
    document.getElementById('statMissing').querySelector('.stat-value').textContent = currentMissingFiles.length;
    document.getElementById('statExtra').querySelector('.stat-value').textContent = currentExtraFiles.length;
};

// Enable/Disable Check Button
const updateCheckButtonState = () => {
    const button = document.getElementById('checkButton');
    button.disabled = !(pdfMap.size > 0 && excelMap.size > 0);
    
    const hint = document.getElementById('actionHint');
    if (pdfMap.size > 0 && excelMap.size > 0) {
        hint.textContent = 'Ready to compare!';
        hint.style.color = 'var(--success)';
    } else {
        hint.textContent = 'Upload folder and Excel file to get started';
        hint.style.color = 'var(--text-tertiary)';
    }
};

// Setup Drag and Drop
const setupDragAndDrop = (dropZone, fileInput) => {
    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.classList.add('drag-over');
    });

    dropZone.addEventListener('dragleave', () => {
        dropZone.classList.remove('drag-over');
    });

    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.classList.remove('drag-over');
        fileInput.files = e.dataTransfer.files;
        fileInput.dispatchEvent(new Event('change'));
    });

    dropZone.addEventListener('click', () => fileInput.click());
};

// Folder Upload Handler
const folderDropZone = document.getElementById('folderDropZone');
const pdfFolderInput = document.getElementById('pdfFolderInput');

setupDragAndDrop(folderDropZone, pdfFolderInput);

pdfFolderInput.addEventListener('change', async (event) => {
    const files = event.target.files;
    const pdfStatus = document.getElementById('folderStatus');
    
    pdfMap.clear();
    folderFileExtension = null;
    document.getElementById('resultsContainer').style.display = 'none';

    if (files.length === 0) {
        pdfStatus.textContent = 'No folder selected.';
        pdfStatus.className = 'upload-status';
        updateCheckButtonState();
        return;
    }

    showLoading();

    setTimeout(() => {
        let expectedExtension = null;
        let inconsistent = false;

        for (const file of files) {
            if (file.name.startsWith('.')) continue;

            const fileNameLower = file.name.toLowerCase();
            const lastDotIndex = fileNameLower.lastIndexOf('.');

            if (lastDotIndex === -1) continue;

            const extension = fileNameLower.substring(lastDotIndex);

            if (expectedExtension === null) {
                expectedExtension = extension;
            } else if (expectedExtension !== extension) {
                inconsistent = true;
                break;
            }

            const baseName = file.name.substring(0, lastDotIndex);
            const normalized = normalizeName(baseName);
            pdfMap.set(normalized, baseName);
        }

        hideLoading();

        if (inconsistent) {
            pdfMap.clear();
            showMessage('Mixed File Types', 
                `The folder contains files with different extensions. Please ensure all files are the same format.`);
            pdfStatus.textContent = '❌ Mixed file types detected.';
            pdfStatus.className = 'upload-status error';
        } else if (pdfMap.size > 0) {
            folderFileExtension = expectedExtension;
            pdfStatus.textContent = `✅ Loaded ${pdfMap.size} files (${expectedExtension.toUpperCase()}) for comparison.`;
            pdfStatus.className = 'upload-status success';
            
            // Show file preview
            const preview = document.getElementById('folderPreview');
            preview.innerHTML = Array.from(pdfMap.values()).slice(0, 3).map(f => 
                `<div class="file-item">${f}${folderFileExtension}</div>`
            ).join('');
            if (pdfMap.size > 3) preview.innerHTML += `<div class="file-item">... and ${pdfMap.size - 3} more</div>`;
            preview.classList.add('show');
        } else {
            pdfStatus.textContent = '⚠️ No readable files found.';
            pdfStatus.className = 'upload-status error';
        }

        updateStats();
        updateCheckButtonState();
    }, 500);
});

// Excel Upload Handler
const excelDropZone = document.getElementById('excelDropZone');
const excelFileInput = document.getElementById('excelFileInput');

setupDragAndDrop(excelDropZone, excelFileInput);

excelFileInput.addEventListener('change', async (event) => {
    const file = event.target.files[0];
    const excelStatus = document.getElementById('excelStatus');

    excelMap.clear();
    document.getElementById('resultsContainer').style.display = 'none';

    if (!file) {
        excelStatus.textContent = 'No Excel/CSV file selected.';
        excelStatus.className = 'upload-status';
        updateCheckButtonState();
        return;
    }

    excelStatus.textContent = `Reading ${file.name}...`;
    showLoading();

    setTimeout(() => {
        const reader = new FileReader();

        reader.onload = (e) => {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const sheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[sheetName];
                const sheetData = XLSX.utils.sheet_to_json(worksheet, { header: 1, raw: false });

                sheetData.forEach(row => {
                    if (Array.isArray(row)) {
                        row.forEach(cellValue => {
                            if (typeof cellValue === 'string' && cellValue.trim() !== '') {
                                const originalName = cellValue.trim();
                                const normalized = normalizeName(originalName);
                                excelMap.set(normalized, originalName);
                            }
                        });
                    }
                });

                if (excelMap.size > 0) {
                    excelStatus.textContent = `✅ Loaded ${excelMap.size} entries from Excel/CSV.`;
                    excelStatus.className = 'upload-status success';
                    
                    // Show file preview
                    const preview = document.getElementById('excelPreview');
                    preview.innerHTML = Array.from(excelMap.values()).slice(0, 3).map(f => 
                        `<div class="file-item">${f}</div>`
                    ).join('');
                    if (excelMap.size > 3) preview.innerHTML += `<div class="file-item">... and ${excelMap.size - 3} more</div>`;
                    preview.classList.add('show');
                } else {
                    excelStatus.textContent = '⚠️ No readable entries found.';
                    excelStatus.className = 'upload-status error';
                }

                hideLoading();
                updateStats();
                updateCheckButtonState();
            } catch (error) {
                hideLoading();
                showMessage('Parsing Error', `Could not read the file: ${error.message}`);
                excelStatus.textContent = 'Error reading file.';
                excelStatus.className = 'upload-status error';
                updateCheckButtonState();
            }
        };

        reader.onerror = () => {
            hideLoading();
            showMessage('File Read Error', 'Failed to read the file. Please try again.');
            excelStatus.textContent = 'File read failed.';
            excelStatus.className = 'upload-status error';
            updateCheckButtonState();
        };

        reader.readAsArrayBuffer(file);
    }, 500);
});

// Check & Compare
document.getElementById('checkButton').addEventListener('click', () => {
    showLoading();

    setTimeout(() => {
        const missing = [];
        const extra = [];

        for (const [normalized, original] of excelMap.entries()) {
            if (!pdfMap.has(normalized)) {
                missing.push(original);
            }
        }

        for (const [normalized, original] of pdfMap.entries()) {
            if (!excelMap.has(normalized)) {
                extra.push(original);
            }
        }

        currentMissingFiles = missing;
        currentExtraFiles = extra;
        allResults = { missing, extra };

        displayResults();
        hideLoading();
        updateStats();
    }, 500);
});

// Display Results
const displayResults = () => {
    const resultsContainer = document.getElementById('resultsContainer');
    const missingSection = document.getElementById('missingFilesSection');
    const extraSection = document.getElementById('extraFilesSection');
    const successMsg = document.getElementById('successMessage');

    missingSection.style.display = 'none';
    extraSection.style.display = 'none';
    successMsg.style.display = 'none';

    document.getElementById('searchSection').style.display = 
        currentMissingFiles.length > 0 || currentExtraFiles.length > 0 ? 'flex' : 'none';

    if (currentMissingFiles.length > 0) {
        document.getElementById('missingCount').textContent = currentMissingFiles.length;
        document.getElementById('missingResults').innerHTML = currentMissingFiles
            .map(name => `<div class="result-item">${name}</div>`)
            .join('');
        missingSection.style.display = 'block';
    }

    if (currentExtraFiles.length > 0) {
        const ext = folderFileExtension || '.file';
        document.getElementById('extraCount').textContent = currentExtraFiles.length;
        document.getElementById('extraResults').innerHTML = currentExtraFiles
            .map(name => `<div class="result-item">${name}${ext}</div>`)
            .join('');
        extraSection.style.display = 'block';
    }

    if (currentMissingFiles.length === 0 && currentExtraFiles.length === 0) {
        successMsg.style.display = 'block';
    }

    resultsContainer.style.display = 'block';
};

// Search & Filter
let currentFilter = 'all';

document.getElementById('searchInput')?.addEventListener('input', (e) => {
    const query = normalizeName(e.target.value);
    filterResults(query, currentFilter);
});

document.querySelectorAll('.filter-btn').forEach(btn => {
    btn.addEventListener('click', () => {
        document.querySelectorAll('.filter-btn').forEach(b => b.classList.remove('active'));
        btn.classList.add('active');
        currentFilter = btn.dataset.filter;
        
        const searchQuery = normalizeName(document.getElementById('searchInput')?.value || '');
        filterResults(searchQuery, currentFilter);
    });
});

const filterResults = (query, filter) => {
    const missingItems = document.querySelectorAll('#missingResults .result-item');
    const extraItems = document.querySelectorAll('#extraResults .result-item');

    missingItems.forEach(item => {
        const shouldShow = (filter === 'all' || filter === 'missing') && 
                          normalizeName(item.textContent).includes(query);
        item.style.display = shouldShow ? 'block' : 'none';
    });

    extraItems.forEach(item => {
        const shouldShow = (filter === 'all' || filter === 'extra') && 
                          normalizeName(item.textContent).includes(query);
        item.style.display = shouldShow ? 'block' : 'none';
    });
};

// Download Functions
const downloadCSV = (data, filename) => {
    if (data.length === 0) {
        showMessage('No Data', `There are no items to download.`);
        return;
    }

    const header = filename.includes('missing') ? 'Name' : 'File_Name';
    const csvContent = [header, ...data].map(item => `"${item.replace(/"/g, '""')}"`).join('\n');
    
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
};

window.downloadMissing = () => {
    downloadCSV(currentMissingFiles, 'missing_files.csv');
};

window.downloadExtra = () => {
    const ext = folderFileExtension || '.file';
    const filesWithExt = currentExtraFiles.map(f => `${f}${ext}`);
    downloadCSV(filesWithExt, 'extra_files.csv');
};

// Export All Results
document.getElementById('exportResults')?.addEventListener('click', () => {
    if (allResults.missing.length === 0 && allResults.extra.length === 0) {
        showMessage('No Data', 'There are no comparison results to export.');
        return;
    }

    // Prepare CSV content
    let csvContent = 'Type,Name\n';
    
    allResults.missing.forEach(item => {
        csvContent += `Missing,"${item.replace(/"/g, '""')}"\n`;
    });

    allResults.extra.forEach(item => {
        const ext = folderFileExtension || '.file';
        csvContent += `Extra,"${item}${ext}".replace(/"/g, '""')\n`;
    });

    // Create and download CSV file
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `comparison_results_${new Date().toISOString().split('T')[0]}.csv`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
});

// Initial State
updateCheckButtonState();
updateStats();
