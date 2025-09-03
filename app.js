// Global variables
let currentWorkbook = null;
let currentSheetData = null;
let currentChart = null;
let selectedChartType = null;
let processedData = null;

// Application state
const appState = {
    currentStep: 'upload',
    fileUploaded: false,
    sheetSelected: false,
    chartConfigured: false,
    isProcessing: false
};

// Chart colors from design system
const CHART_COLORS = ['#1FB8CD', '#FFC185', '#B4413C', '#ECEBD5', '#5D878F', '#DB4545', '#D2BA4C', '#964325', '#944454', '#13343B'];

// Initialize application
document.addEventListener('DOMContentLoaded', function() {
    initializeUpload();
    initializeEventListeners();
    console.log('📊 Data Visualizer initialized');
});

// File Upload Functionality
function initializeUpload() {
    const uploadArea = document.getElementById('uploadArea');
    const fileInput = document.getElementById('fileInput');

    if (!uploadArea || !fileInput) {
        console.error('Upload elements not found');
        return;
    }

    // Click to upload
    uploadArea.addEventListener('click', function(e) {
        e.preventDefault();
        e.stopPropagation();
        fileInput.click();
    });

    // File input change
    fileInput.addEventListener('change', handleFileSelect);

    // Drag and drop events
    uploadArea.addEventListener('dragover', handleDragOver);
    uploadArea.addEventListener('dragleave', handleDragLeave);
    uploadArea.addEventListener('drop', handleDrop);

    // Prevent default drag behaviors on document
    document.addEventListener('dragover', (e) => e.preventDefault());
    document.addEventListener('drop', (e) => e.preventDefault());
}

function handleDragOver(e) {
    e.preventDefault();
    e.stopPropagation();
    const uploadArea = document.getElementById('uploadArea');
    if (uploadArea) uploadArea.classList.add('dragover');
}

function handleDragLeave(e) {
    e.preventDefault();
    e.stopPropagation();
    const uploadArea = document.getElementById('uploadArea');
    if (uploadArea && !uploadArea.contains(e.relatedTarget)) {
        uploadArea.classList.remove('dragover');
    }
}

function handleDrop(e) {
    e.preventDefault();
    e.stopPropagation();
    const uploadArea = document.getElementById('uploadArea');
    if (uploadArea) uploadArea.classList.remove('dragover');
    
    const files = e.dataTransfer.files;
    if (files.length > 0) {
        processSelectedFile(files[0]);
    }
}

function handleFileSelect(e) {
    const file = e.target.files[0];
    if (!file) return;
    
    processSelectedFile(file);
}

function processSelectedFile(file) {
    if (appState.isProcessing) {
        showError("Please wait for the current file to finish processing.");
        return;
    }

    // Validate file type
    const validTypes = ['.xlsx', '.xls'];
    const fileName = file.name.toLowerCase();
    const fileExtension = '.' + fileName.split('.').pop();
    
    if (!validTypes.includes(fileExtension)) {
        showError("Invalid file type. Please upload an Excel file (.xlsx or .xls).", 
                 `File type: ${fileExtension}. Only .xlsx and .xls files are supported.`);
        return;
    }

    // Validate file size (10MB)
    const maxSize = 10 * 1024 * 1024;
    if (file.size > maxSize) {
        showError("File too large. Please upload a file smaller than 10MB.", 
                 `File size: ${formatFileSize(file.size)}. Maximum allowed: 10MB.`);
        return;
    }

    // Validate file is not empty
    if (file.size === 0) {
        showError("Empty file detected. Please upload a valid Excel file.", 
                 "The selected file appears to be empty or corrupted.");
        return;
    }

    // Show file info and start processing
    displayFileInfo(file);
    processExcelFile(file);
}

function displayFileInfo(file) {
    const fileInfo = document.getElementById('fileInfo');
    const fileName = document.getElementById('fileName');
    const fileSize = document.getElementById('fileSize');
    const fileStatus = document.getElementById('fileStatus');
    
    if (fileName) fileName.textContent = file.name;
    if (fileSize) fileSize.textContent = formatFileSize(file.size);
    if (fileStatus) {
        fileStatus.textContent = 'Processing...';
        fileStatus.className = 'status status--info';
    }
    
    if (fileInfo) fileInfo.classList.remove('hidden');
    appState.fileUploaded = true;
}

function formatFileSize(bytes) {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
}

// Excel Processing with enhanced error handling
function processExcelFile(file) {
    appState.isProcessing = true;
    showLoadingWithSteps();
    updateLoadingStep(1, 'Reading file...');
    
    const reader = new FileReader();
    
    reader.onload = function(e) {
        try {
            updateLoadingStep(2, 'Processing sheets...');
            
            const data = new Uint8Array(e.target.result);
            
            // Attempt to read the Excel file
            try {
                currentWorkbook = XLSX.read(data, { 
                    type: 'array',
                    cellDates: true,
                    cellNF: false,
                    cellStyles: false
                });
            } catch (xlsxError) {
                throw new Error(`Failed to parse Excel file: ${xlsxError.message}`);
            }
            
            const sheetNames = currentWorkbook.SheetNames;
            
            if (!sheetNames || sheetNames.length === 0) {
                throw new Error("No worksheets found in the Excel file");
            }
            
            updateLoadingStep(3, 'Analyzing data...');
            
            setTimeout(() => {
                if (sheetNames.length === 1) {
                    // Only one sheet, process directly
                    processSheet(sheetNames[0]);
                } else {
                    // Multiple sheets, show selection
                    showSheetSelection(sheetNames);
                }
            }, 500); // Small delay for user experience
            
        } catch (error) {
            console.error('Error processing Excel file:', error);
            hideLoading();
            appState.isProcessing = false;
            updateFileStatus('error', 'Processing failed');
            
            const errorMsg = error.message || "Unknown error occurred";
            showError("Umm, did you check the excel sheet bro?", 
                     `Technical details: ${errorMsg}`);
        }
    };
    
    reader.onerror = function(error) {
        console.error('File reading error:', error);
        hideLoading();
        appState.isProcessing = false;
        updateFileStatus('error', 'Failed to read file');
        showError("Failed to read the file. The file might be corrupted or in an unsupported format.", 
                 "Please try with a different Excel file.");
    };
    
    reader.readAsArrayBuffer(file);
}

function updateFileStatus(type, message) {
    const fileStatus = document.getElementById('fileStatus');
    if (fileStatus) {
        fileStatus.textContent = message;
        fileStatus.className = `status status--${type}`;
    }
}

function showSheetSelection(sheetNames) {
    hideLoading();
    appState.isProcessing = false;
    updateFileStatus('success', 'File loaded successfully');
    
    const sheetSelect = document.getElementById('sheetSelect');
    const sheetSelection = document.getElementById('sheetSelection');
    const sheetCount = document.getElementById('sheetCount');
    
    // Clear previous options
    if (sheetSelect) {
        sheetSelect.innerHTML = '<option value="">Choose a sheet...</option>';
        
        // Add sheet options with preview info
        sheetNames.forEach(sheetName => {
            const option = document.createElement('option');
            option.value = sheetName;
            
            // Try to get row count for preview
            try {
                const worksheet = currentWorkbook.Sheets[sheetName];
                const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1');
                const rowCount = range.e.r + 1;
                option.textContent = `${sheetName} (${rowCount} rows)`;
            } catch (e) {
                option.textContent = sheetName;
            }
            
            sheetSelect.appendChild(option);
        });
    }
    
    if (sheetCount) {
        sheetCount.textContent = `${sheetNames.length} sheets found`;
    }
    
    if (sheetSelection) sheetSelection.classList.remove('hidden');
    appState.currentStep = 'sheet-selection';
    
    showSuccessToast('File loaded successfully', `Found ${sheetNames.length} worksheets`);
}

function processSheet(sheetName) {
    try {
        updateLoadingStep(3, 'Analyzing data...');
        
        const worksheet = currentWorkbook.Sheets[sheetName];
        
        if (!worksheet) {
            throw new Error(`Worksheet '${sheetName}' not found`);
        }
        
        // Check if worksheet has data
        if (!worksheet['!ref']) {
            throw new Error(`Worksheet '${sheetName}' appears to be empty`);
        }
        
        // Convert sheet to array with header detection
        const rawData = XLSX.utils.sheet_to_json(worksheet, { 
            header: 1,
            defval: null,
            blankrows: false
        });
        
        if (!rawData || rawData.length < 2) {
            throw new Error("Sheet must contain at least 2 rows (header + data)");
        }
        
        // Filter out completely empty rows
        currentSheetData = rawData.filter(row => {
            return row.some(cell => cell !== null && cell !== undefined && String(cell).trim() !== '');
        });
        
        if (currentSheetData.length < 2) {
            throw new Error("After removing empty rows, sheet must contain at least 2 rows");
        }
        
        // Analyze data types for better column mapping
        processedData = analyzeSheetData(currentSheetData);
        
        updateLoadingStep(4, 'Ready!');
        
        setTimeout(() => {
            hideLoading();
            appState.isProcessing = false;
            updateFileStatus('success', 'Ready for visualization');
            displayDataPreview();
            showChartConfiguration();
            
            appState.sheetSelected = true;
            appState.currentStep = 'configuration';
            
            showSuccessToast('Data processed successfully', 
                           `${currentSheetData.length - 1} rows, ${currentSheetData[0].length} columns`);
        }, 500);
        
    } catch (error) {
        console.error('Error processing sheet:', error);
        hideLoading();
        appState.isProcessing = false;
        updateFileStatus('error', 'Sheet processing failed');
        
        showError("Umm, did you check the excel sheet bro?", 
                 `Sheet: ${sheetName}. ${error.message}`);
    }
}

function analyzeSheetData(data) {
    const headers = data[0];
    const rows = data.slice(1);
    
    const columnAnalysis = headers.map((header, index) => {
        const values = rows.map(row => row[index]).filter(val => val !== null && val !== undefined);
        
        // Analyze data types
        let numericCount = 0;
        let dateCount = 0;
        let textCount = 0;
        
        values.forEach(val => {
            if (val instanceof Date || !isNaN(Date.parse(val))) {
                dateCount++;
            } else if (!isNaN(parseFloat(val)) && isFinite(val)) {
                numericCount++;
            } else {
                textCount++;
            }
        });
        
        const total = values.length;
        const predominantType = 
            numericCount / total > 0.7 ? 'numeric' :
            dateCount / total > 0.7 ? 'date' :
            'text';
        
        return {
            index,
            header: header || `Column ${index + 1}`,
            type: predominantType,
            sampleValues: values.slice(0, 3),
            totalValues: total,
            uniqueValues: new Set(values).size
        };
    });
    
    return {
        headers,
        rows,
        columnAnalysis,
        totalRows: rows.length,
        totalColumns: headers.length
    };
}

// Event Listeners
function initializeEventListeners() {
    // Sheet selection
    const sheetSelect = document.getElementById('sheetSelect');
    const confirmSheet = document.getElementById('confirmSheet');
    
    if (sheetSelect && confirmSheet) {
        sheetSelect.addEventListener('change', function() {
            confirmSheet.disabled = !this.value;
            
            // Show sheet preview
            if (this.value) {
                showSheetPreview(this.value);
            }
        });
        
        confirmSheet.addEventListener('click', function() {
            const selectedSheet = sheetSelect.value;
            if (selectedSheet) {
                document.getElementById('sheetSelection').classList.add('hidden');
                showLoadingWithSteps();
                setTimeout(() => processSheet(selectedSheet), 200);
            }
        });
    }
    
    // File removal
    const removeFile = document.getElementById('removeFile');
    if (removeFile) {
        removeFile.addEventListener('click', function(e) {
            e.stopPropagation();
            resetApplication();
        });
    }
    
    // Reset buttons
    const resetUpload = document.getElementById('resetUpload');
    const resetConfig = document.getElementById('resetConfig');
    const newVisualization = document.getElementById('newVisualization');
    
    if (resetUpload) resetUpload.addEventListener('click', resetApplication);
    if (resetConfig) resetConfig.addEventListener('click', resetConfiguration);
    if (newVisualization) newVisualization.addEventListener('click', resetApplication);
    
    // Chart type selection
    document.querySelectorAll('.chart-type-option').forEach(option => {
        option.addEventListener('click', function() {
            selectChartType(this.dataset.type);
        });
    });
    
    // Axis selection with preview
    const xAxisSelect = document.getElementById('xAxisSelect');
    const yAxisSelect = document.getElementById('yAxisSelect');
    
    if (xAxisSelect) {
        xAxisSelect.addEventListener('change', function() {
            updateAxisPreview('x', this.value);
            validateChartConfig();
        });
    }
    
    if (yAxisSelect) {
        yAxisSelect.addEventListener('change', function() {
            updateAxisPreview('y', this.value);
            validateChartConfig();
        });
    }
    
    // Generate chart
    const generateChart = document.getElementById('generateChart');
    if (generateChart) {
        generateChart.addEventListener('click', handleGenerateChart);
    }
    
    // Download chart functionality
    const downloadChart = document.getElementById('downloadChart');
    if (downloadChart) {
        downloadChart.addEventListener('click', function() {
            showSuccessToast('Chart Download', 'Right-click the chart and select "Save image as..." to download');
        });
    }
}

function showSheetPreview(sheetName) {
    const sheetPreview = document.getElementById('sheetPreview');
    if (!sheetPreview || !currentWorkbook) return;
    
    try {
        const worksheet = currentWorkbook.Sheets[sheetName];
        const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1');
        const rowCount = range.e.r + 1;
        const colCount = range.e.c + 1;
        
        sheetPreview.innerHTML = `
            <strong>${sheetName}</strong><br>
            ${rowCount} rows × ${colCount} columns
        `;
    } catch (e) {
        sheetPreview.innerHTML = `<strong>${sheetName}</strong><br>Unable to preview`;
    }
}

// Data Preview
function displayDataPreview() {
    const previewTable = document.getElementById('previewTable');
    const dataPreview = document.getElementById('dataPreview');
    const dataRows = document.getElementById('dataRows');
    const dataColumns = document.getElementById('dataColumns');
    
    if (!processedData || !processedData.headers) return;
    
    const { headers, rows } = processedData;
    const previewRows = rows.slice(0, 5); // Show first 5 rows
    
    let tableHTML = '<table>';
    
    // Headers with type indicators
    tableHTML += '<thead><tr>';
    headers.forEach((header, index) => {
        const columnInfo = processedData.columnAnalysis[index];
        const typeIcon = 
            columnInfo.type === 'numeric' ? '🔢' :
            columnInfo.type === 'date' ? '📅' : 
            '📝';
        
        tableHTML += `<th>
            ${typeIcon} ${header || 'Column ' + (index + 1)}
            <div style="font-weight: normal; font-size: 10px; opacity: 0.7;">
                ${columnInfo.type}
            </div>
        </th>`;
    });
    tableHTML += '</tr></thead>';
    
    // Data rows
    tableHTML += '<tbody>';
    previewRows.forEach(row => {
        tableHTML += '<tr>';
        headers.forEach((_, index) => {
            const value = row[index];
            const displayValue = value === null || value === undefined ? '' : String(value);
            tableHTML += `<td>${displayValue}</td>`;
        });
        tableHTML += '</tr>';
    });
    tableHTML += '</tbody></table>';
    
    if (rows.length > 5) {
        tableHTML += `<p style="text-align: center; margin-top: 16px; color: var(--color-text-secondary); font-size: var(--font-size-sm);">
            Showing first 5 rows of ${rows.length} total rows
        </p>`;
    }
    
    if (previewTable) previewTable.innerHTML = tableHTML;
    if (dataRows) dataRows.textContent = `${rows.length} rows`;
    if (dataColumns) dataColumns.textContent = `${headers.length} columns`;
    if (dataPreview) dataPreview.classList.remove('hidden');
}

// Chart Configuration
function showChartConfiguration() {
    const chartConfig = document.getElementById('chartConfig');
    const xAxisSelect = document.getElementById('xAxisSelect');
    const yAxisSelect = document.getElementById('yAxisSelect');
    
    if (!processedData || !processedData.columnAnalysis) return;
    
    const { columnAnalysis } = processedData;
    
    // Clear previous options
    if (xAxisSelect) {
        xAxisSelect.innerHTML = '<option value="">Select column...</option>';
        columnAnalysis.forEach((col, index) => {
            const option = document.createElement('option');
            option.value = index;
            option.textContent = `${col.header} (${col.type})`;
            xAxisSelect.appendChild(option);
        });
    }
    
    if (yAxisSelect) {
        yAxisSelect.innerHTML = '<option value="">Select column...</option>';
        columnAnalysis.forEach((col, index) => {
            const option = document.createElement('option');
            option.value = index;
            option.textContent = `${col.header} (${col.type})`;
            // Prefer numeric columns for Y-axis
            if (col.type === 'numeric') {
                option.textContent += ' ⭐';
            }
            yAxisSelect.appendChild(option);
        });
    }
    
    if (chartConfig) chartConfig.classList.remove('hidden');
}

function selectChartType(type) {
    // Remove previous selection
    document.querySelectorAll('.chart-type-option').forEach(option => {
        option.classList.remove('selected');
    });
    
    // Select current type
    const selectedOption = document.querySelector(`[data-type="${type}"]`);
    if (selectedOption) {
        selectedOption.classList.add('selected');
        selectedChartType = type;
    }
    
    validateChartConfig();
}

function updateAxisPreview(axis, columnIndex) {
    const previewElement = document.getElementById(`${axis}AxisPreview`);
    if (!previewElement || !processedData || columnIndex === '') return;
    
    const columnInfo = processedData.columnAnalysis[parseInt(columnIndex)];
    if (!columnInfo) return;
    
    const previewValues = columnInfo.sampleValues.slice(0, 3).map(val => String(val)).join(', ');
    
    previewElement.innerHTML = `
        <span class="preview-label">Preview:</span>
        <span class="preview-values">${previewValues}${columnInfo.sampleValues.length > 3 ? '...' : ''}</span>
    `;
}

function validateChartConfig() {
    const xAxisValue = document.getElementById('xAxisSelect')?.value;
    const yAxisValue = document.getElementById('yAxisSelect')?.value;
    const generateBtn = document.getElementById('generateChart');
    
    // Update validation UI
    updateValidationIcon('chartTypeValidation', !!selectedChartType);
    updateValidationIcon('xAxisValidation', !!xAxisValue);
    updateValidationIcon('yAxisValidation', !!yAxisValue);
    
    // Additional validation: check if columns are different
    const columnsAreDifferent = xAxisValue && yAxisValue && xAxisValue !== yAxisValue;
    
    const isValid = selectedChartType && xAxisValue && yAxisValue && columnsAreDifferent;
    
    if (generateBtn) {
        generateBtn.disabled = !isValid;
    }
    
    // Show warning if same column selected for both axes
    if (xAxisValue && yAxisValue && xAxisValue === yAxisValue) {
        showError("X-axis and Y-axis cannot use the same column", 
                 "Please select different columns for X and Y axes.");
    }
}

function updateValidationIcon(elementId, isValid) {
    const element = document.getElementById(elementId);
    if (element) {
        element.textContent = isValid ? '✅' : '❌';
    }
}

// Chart Generation
function handleGenerateChart() {
    if (!selectedChartType || !processedData || appState.isProcessing) return;
    
    const xAxisIndex = parseInt(document.getElementById('xAxisSelect').value);
    const yAxisIndex = parseInt(document.getElementById('yAxisSelect').value);
    
    if (isNaN(xAxisIndex) || isNaN(yAxisIndex) || xAxisIndex === yAxisIndex) {
        showError("Invalid column selection", "Please select different valid columns for X and Y axes.");
        return;
    }
    
    showLoading();
    appState.isProcessing = true;
    
    setTimeout(() => {
        try {
            generateChart(xAxisIndex, yAxisIndex);
        } catch (error) {
            console.error('Chart generation error:', error);
            hideLoading();
            appState.isProcessing = false;
            showError("Chart generation failed", error.message);
        }
    }, 300);
}

function generateChart(xAxisIndex, yAxisIndex) {
    try {
        const { rows, columnAnalysis } = processedData;
        const labels = [];
        const data = [];
        
        // Extract and validate data
        rows.forEach((row, index) => {
            const xValue = row[xAxisIndex];
            const yValue = row[yAxisIndex];
            
            // Skip rows with missing critical data
            if (xValue === null || xValue === undefined || 
                yValue === null || yValue === undefined) {
                return;
            }
            
            const xLabel = String(xValue).trim();
            if (xLabel === '') return;
            
            labels.push(xLabel);
            
            // Handle different chart types
            if (selectedChartType === 'pie' || selectedChartType === 'doughnut') {
                // For pie charts, try to parse as number, fall back to 1
                const numericValue = parseFloat(yValue);
                data.push(isNaN(numericValue) ? 1 : Math.abs(numericValue));
            } else {
                // For other charts, require numeric data
                const numericValue = parseFloat(yValue);
                if (isNaN(numericValue)) {
                    throw new Error(`Non-numeric data found in ${columnAnalysis[yAxisIndex].header}. Row ${index + 2}: "${yValue}"`);
                }
                data.push(numericValue);
            }
        });
        
        if (labels.length === 0) {
            throw new Error("No valid data points found. Please check your data for empty cells.");
        }
        
        if (data.length === 0) {
            throw new Error("No valid numeric data found for the selected Y-axis column.");
        }
        
        createChart(labels, data, xAxisIndex, yAxisIndex);
        
    } catch (error) {
        hideLoading();
        appState.isProcessing = false;
        throw error;
    }
}

function createChart(labels, data, xAxisIndex, yAxisIndex) {
    const ctx = document.getElementById('dataChart')?.getContext('2d');
    if (!ctx) {
        throw new Error("Chart canvas not found");
    }
    
    // Destroy existing chart
    if (currentChart) {
        currentChart.destroy();
        currentChart = null;
    }
    
    const xAxisLabel = processedData.columnAnalysis[xAxisIndex].header;
    const yAxisLabel = processedData.columnAnalysis[yAxisIndex].header;
    
    const chartConfig = {
        type: selectedChartType,
        data: {
            labels: labels,
            datasets: [{
                label: yAxisLabel,
                data: data,
                backgroundColor: selectedChartType === 'pie' || selectedChartType === 'doughnut' ? 
                    CHART_COLORS.slice(0, data.length) : 
                    selectedChartType === 'line' ? 'rgba(31, 184, 205, 0.1)' :
                    CHART_COLORS[0],
                borderColor: selectedChartType === 'line' || selectedChartType === 'area' ? 
                    CHART_COLORS[0] : 
                    selectedChartType === 'pie' || selectedChartType === 'doughnut' ?
                    CHART_COLORS.slice(0, data.length) :
                    CHART_COLORS[0],
                borderWidth: selectedChartType === 'line' || selectedChartType === 'area' ? 3 : 1,
                fill: selectedChartType === 'area',
                tension: selectedChartType === 'line' || selectedChartType === 'area' ? 0.4 : 0,
                pointBackgroundColor: selectedChartType === 'line' || selectedChartType === 'area' ? CHART_COLORS[0] : undefined,
                pointBorderColor: selectedChartType === 'line' || selectedChartType === 'area' ? '#fff' : undefined,
                pointBorderWidth: selectedChartType === 'line' || selectedChartType === 'area' ? 2 : undefined,
                pointRadius: selectedChartType === 'scatter' ? 6 : undefined
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                title: {
                    display: true,
                    text: `${yAxisLabel} vs ${xAxisLabel}`,
                    font: {
                        size: 16,
                        weight: 'bold'
                    },
                    padding: {
                        top: 10,
                        bottom: 30
                    }
                },
                legend: {
                    display: selectedChartType === 'pie' || selectedChartType === 'doughnut',
                    position: 'bottom',
                    labels: {
                        padding: 20,
                        usePointStyle: true
                    }
                },
                tooltip: {
                    mode: 'index',
                    intersect: false,
                    backgroundColor: 'rgba(0,0,0,0.8)',
                    titleColor: '#fff',
                    bodyColor: '#fff',
                    borderColor: CHART_COLORS[0],
                    borderWidth: 1,
                    cornerRadius: 8,
                    displayColors: true
                }
            },
            animation: {
                duration: 1000,
                easing: 'easeOutQuart'
            }
        }
    };
    
    // Add scales for non-pie charts
    if (selectedChartType !== 'pie' && selectedChartType !== 'doughnut') {
        chartConfig.options.scales = {
            y: {
                beginAtZero: true,
                title: {
                    display: true,
                    text: yAxisLabel,
                    font: {
                        weight: 'bold'
                    }
                },
                grid: {
                    color: 'rgba(0,0,0,0.1)'
                }
            },
            x: {
                title: {
                    display: true,
                    text: xAxisLabel,
                    font: {
                        weight: 'bold'
                    }
                },
                grid: {
                    color: 'rgba(0,0,0,0.1)'
                }
            }
        };
    }
    
    // Create the chart
    currentChart = new Chart(ctx, chartConfig);
    
    // Show chart display section
    hideLoading();
    appState.isProcessing = false;
    
    const chartDisplay = document.getElementById('chartDisplay');
    if (chartDisplay) {
        chartDisplay.classList.remove('hidden');
    }
    
    // Update chart info
    updateChartInfo(labels.length, xAxisLabel, yAxisLabel);
    
    // Scroll to chart
    if (chartDisplay) {
        chartDisplay.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
    
    appState.chartConfigured = true;
    
    showSuccessToast('Chart created successfully!', 
                   `${getChartTypeLabel(selectedChartType)} with ${labels.length} data points`);
}

function updateChartInfo(dataPoints, xAxisLabel, yAxisLabel) {
    const chartTypeInfo = document.getElementById('chartTypeInfo');
    const chartDataInfo = document.getElementById('chartDataInfo');
    
    if (chartTypeInfo) {
        chartTypeInfo.textContent = getChartTypeLabel(selectedChartType);
    }
    
    if (chartDataInfo) {
        chartDataInfo.textContent = `${dataPoints} data points • X: ${xAxisLabel} • Y: ${yAxisLabel}`;
    }
}

function getChartTypeLabel(type) {
    const labels = {
        bar: 'Bar Chart',
        line: 'Line Chart', 
        pie: 'Pie Chart',
        doughnut: 'Doughnut Chart',
        area: 'Area Chart',
        scatter: 'Scatter Plot'
    };
    return labels[type] || type;
}

// Enhanced Loading States
function showLoadingWithSteps() {
    showLoading();
    // Reset all steps
    for (let i = 1; i <= 4; i++) {
        const step = document.getElementById(`step${i}`);
        if (step) {
            step.classList.remove('active', 'complete');
        }
    }
    // Activate first step
    const step1 = document.getElementById('step1');
    if (step1) step1.classList.add('active');
}

function updateLoadingStep(stepNumber, message) {
    const loadingText = document.getElementById('loadingText');
    if (loadingText) loadingText.textContent = message;
    
    // Update step states
    for (let i = 1; i <= 4; i++) {
        const step = document.getElementById(`step${i}`);
        if (step) {
            step.classList.remove('active', 'complete');
            if (i < stepNumber) {
                step.classList.add('complete');
            } else if (i === stepNumber) {
                step.classList.add('active');
            }
        }
    }
}

function showLoading() {
    const loadingIndicator = document.getElementById('loadingIndicator');
    if (loadingIndicator) loadingIndicator.classList.remove('hidden');
}

function hideLoading() {
    const loadingIndicator = document.getElementById('loadingIndicator');
    if (loadingIndicator) loadingIndicator.classList.add('hidden');
}

// Enhanced Error Handling
function showError(message, details = null) {
    const errorMessage = document.getElementById('errorMessage');
    const errorModal = document.getElementById('errorModal');
    const errorDetails = document.getElementById('errorDetails');
    
    if (errorMessage) errorMessage.textContent = message;
    
    if (details && errorDetails) {
        errorDetails.innerHTML = `<p>${details}</p>`;
        errorDetails.classList.remove('hidden');
    } else if (errorDetails) {
        errorDetails.classList.add('hidden');
    }
    
    if (errorModal) errorModal.classList.remove('hidden');
    
    console.error('Application Error:', message, details);
}

function closeErrorModal() {
    const errorModal = document.getElementById('errorModal');
    if (errorModal) errorModal.classList.add('hidden');
}

// Success Toast
function showSuccessToast(title, message) {
    const successToast = document.getElementById('successToast');
    const successMessage = document.getElementById('successMessage');
    
    if (successMessage) {
        successMessage.innerHTML = `<strong>${title}</strong><br><span>${message}</span>`;
    }
    
    if (successToast) {
        successToast.classList.remove('hidden');
        
        // Auto-hide after 4 seconds
        setTimeout(() => {
            successToast.classList.add('hidden');
        }, 4000);
    }
}

// Progress Bar
function updateProgress(percent, text) {
    const progressBar = document.getElementById('progressBar');
    const progressFill = document.getElementById('progressFill');
    const progressText = document.getElementById('progressText');
    const progressPercent = document.getElementById('progressPercent');
    
    if (progressBar) progressBar.classList.remove('hidden');
    if (progressFill) progressFill.style.width = `${percent}%`;
    if (progressText) progressText.textContent = text;
    if (progressPercent) progressPercent.textContent = `${percent}%`;
}

function hideProgress() {
    const progressBar = document.getElementById('progressBar');
    if (progressBar) progressBar.classList.add('hidden');
}

// Reset Functions
function resetApplication() {
    if (appState.isProcessing) {
        showError("Please wait for the current operation to complete before resetting.");
        return;
    }
    
    // Reset state
    currentWorkbook = null;
    currentSheetData = null;
    processedData = null;
    selectedChartType = null;
    appState.currentStep = 'upload';
    appState.fileUploaded = false;
    appState.sheetSelected = false;
    appState.chartConfigured = false;
    appState.isProcessing = false;
    
    // Destroy chart
    if (currentChart) {
        currentChart.destroy();
        currentChart = null;
    }
    
    // Reset UI
    const fileInput = document.getElementById('fileInput');
    if (fileInput) fileInput.value = '';
    
    const elements = [
        'fileInfo', 'sheetSelection', 'dataPreview', 'chartConfig', 'chartDisplay', 'progressBar'
    ];
    
    elements.forEach(id => {
        const element = document.getElementById(id);
        if (element) element.classList.add('hidden');
    });
    
    // Clear selections
    document.querySelectorAll('.chart-type-option').forEach(option => {
        option.classList.remove('selected');
    });
    
    // Reset form elements
    const xAxisSelect = document.getElementById('xAxisSelect');
    const yAxisSelect = document.getElementById('yAxisSelect');
    const generateChart = document.getElementById('generateChart');
    
    if (xAxisSelect) xAxisSelect.value = '';
    if (yAxisSelect) yAxisSelect.value = '';
    if (generateChart) generateChart.disabled = true;
    
    // Clear previews
    const previews = ['xAxisPreview', 'yAxisPreview'];
    previews.forEach(id => {
        const element = document.getElementById(id);
        if (element) {
            element.innerHTML = `
                <span class="preview-label">Preview:</span>
                <span class="preview-values">Select a column to see preview</span>
            `;
        }
    });
    
    // Reset validation icons
    ['chartTypeValidation', 'xAxisValidation', 'yAxisValidation'].forEach(id => {
        updateValidationIcon(id, false);
    });
    
    // Scroll to top
    window.scrollTo({ top: 0, behavior: 'smooth' });
    
    console.log('Application reset successfully');
}

function resetConfiguration() {
    if (appState.isProcessing) {
        showError("Please wait for the current operation to complete.");
        return;
    }
    
    selectedChartType = null;
    
    if (currentChart) {
        currentChart.destroy();
        currentChart = null;
    }
    
    const chartDisplay = document.getElementById('chartDisplay');
    if (chartDisplay) chartDisplay.classList.add('hidden');
    
    document.querySelectorAll('.chart-type-option').forEach(option => {
        option.classList.remove('selected');
    });
    
    const xAxisSelect = document.getElementById('xAxisSelect');
    const yAxisSelect = document.getElementById('yAxisSelect');
    const generateChart = document.getElementById('generateChart');
    
    if (xAxisSelect) xAxisSelect.value = '';
    if (yAxisSelect) yAxisSelect.value = '';
    if (generateChart) generateChart.disabled = true;
    
    // Clear previews
    const previews = ['xAxisPreview', 'yAxisPreview'];
    previews.forEach(id => {
        const element = document.getElementById(id);
        if (element) {
            element.innerHTML = `
                <span class="preview-label">Preview:</span>
                <span class="preview-values">Select a column to see preview</span>
            `;
        }
    });
    
    // Reset validation icons
    ['chartTypeValidation', 'xAxisValidation', 'yAxisValidation'].forEach(id => {
        updateValidationIcon(id, false);
    });
    
    appState.chartConfigured = false;
    appState.currentStep = 'configuration';
    
    console.log('Configuration reset successfully');
}

// Make functions available globally
window.closeErrorModal = closeErrorModal;

// Error handling for uncaught errors
window.addEventListener('error', function(event) {
    console.error('Uncaught error:', event.error);
    hideLoading();
    appState.isProcessing = false;
    showError('An unexpected error occurred', event.error?.message || 'Unknown error');
});

window.addEventListener('unhandledrejection', function(event) {
    console.error('Unhandled promise rejection:', event.reason);
    hideLoading();
    appState.isProcessing = false;
    showError('An unexpected error occurred', event.reason?.message || 'Promise rejection');
});

console.log('📊 Data Visualizer loaded successfully');