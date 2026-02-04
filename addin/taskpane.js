/**
 * Excel Query Assistant - Taskpane JavaScript
 * Handles Office.js integration and API communication
 */

// Configuration
const CONFIG = {
    apiEndpoint: localStorage.getItem('apiEndpoint') || 'http://localhost:8000',
    maxHistoryItems: 10
};

// State
let queryHistory = [];
let lastResults = null;

// Initialize when Office.js is ready
Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        console.log('Excel Query Assistant initialized');
        initializeApp();
    }
});

/**
 * Initialize the application after Office.js is ready
 */
function initializeApp() {
    // Bind event listeners
    bindEventListeners();

    // Check API connection
    checkApiConnection();

    // Load history from localStorage
    loadHistory();

    // Enable submit button when there's input
    document.getElementById('query-input').addEventListener('input', function () {
        document.getElementById('btn-submit').disabled = !this.value.trim();
    });
}

/**
 * Bind all event listeners
 */
function bindEventListeners() {
    // Query submission
    document.getElementById('btn-submit').addEventListener('click', submitQuery);
    document.getElementById('query-input').addEventListener('keydown', (e) => {
        if (e.key === 'Enter' && !e.shiftKey) {
            e.preventDefault();
            submitQuery();
        }
    });

    // File handling
    document.getElementById('btn-use-current').addEventListener('click', useCurrentSheet);
    document.getElementById('file-input').addEventListener('change', handleFileUpload);

    // Example queries
    document.querySelectorAll('.example-btn').forEach(btn => {
        btn.addEventListener('click', () => {
            document.getElementById('query-input').value = btn.dataset.query;
            document.getElementById('btn-submit').disabled = false;
        });
    });

    // Results actions
    document.getElementById('btn-insert').addEventListener('click', insertToSheet);
    document.getElementById('btn-copy').addEventListener('click', copyResults);

    // Settings
    document.getElementById('btn-settings').addEventListener('click', openSettings);
    document.getElementById('btn-save-settings').addEventListener('click', saveSettings);
    document.querySelectorAll('.modal-close').forEach(btn => {
        btn.addEventListener('click', closeModal);
    });

    // Status banner close
    document.getElementById('status-close').addEventListener('click', hideStatus);
}

/**
 * Check API connection status
 */
async function checkApiConnection() {
    const indicator = document.getElementById('connection-indicator');
    const text = document.getElementById('connection-text');

    try {
        const response = await fetch(`${CONFIG.apiEndpoint}/health`);
        if (response.ok) {
            indicator.classList.remove('disconnected');
            indicator.classList.add('connected');
            text.textContent = 'Connected';
        } else {
            throw new Error('API not responding');
        }
    } catch (error) {
        indicator.classList.remove('connected');
        indicator.classList.add('disconnected');
        text.textContent = 'Disconnected';
    }
}

/**
 * Use current Excel sheet as data source
 */
async function useCurrentSheet() {
    showLoading();

    try {
        await Excel.run(async (context) => {
            // Get the active worksheet
            const sheet = context.workbook.worksheets.getActiveWorksheet();
            const usedRange = sheet.getUsedRange();
            usedRange.load(['values', 'rowCount', 'columnCount']);

            await context.sync();

            if (usedRange.values.length === 0) {
                showStatus('No data found in the current sheet', 'warning');
                hideLoading();
                return;
            }

            // Convert to blob and upload
            const csvContent = convertToCSV(usedRange.values);
            const blob = new Blob([csvContent], { type: 'text/csv' });

            // Create a temporary Excel file using the CSV data
            // For simplicity, we'll create a form and send as Excel
            const formData = new FormData();

            // Convert CSV to a simple XLSX via the backend or use CSV directly
            // For now, we'll show a message asking to upload the file
            showStatus('Please use "Upload File" to load an Excel file directly', 'warning');
            hideLoading();
        });
    } catch (error) {
        console.error('Error reading sheet:', error);
        showStatus('Error reading current sheet: ' + error.message, 'error');
        hideLoading();
    }
}

/**
 * Convert array to CSV string
 */
function convertToCSV(data) {
    return data.map(row =>
        row.map(cell => {
            if (cell === null || cell === undefined) return '';
            const str = String(cell);
            if (str.includes(',') || str.includes('"') || str.includes('\n')) {
                return `"${str.replace(/"/g, '""')}"`;
            }
            return str;
        }).join(',')
    ).join('\n');
}

/**
 * Handle file upload
 */
async function handleFileUpload(event) {
    const file = event.target.files[0];
    if (!file) return;

    showLoading();

    const formData = new FormData();
    formData.append('file', file);

    try {
        const response = await fetch(`${CONFIG.apiEndpoint}/upload`, {
            method: 'POST',
            body: formData
        });

        const result = await response.json();

        if (result.success) {
            updateFileStatus(file.name, result.columns, result.row_count);
            showStatus(`Loaded: ${result.message}`, 'success');
        } else {
            showStatus(`Upload failed: ${result.error}`, 'error');
        }
    } catch (error) {
        console.error('Upload error:', error);
        showStatus('Failed to upload file. Is the server running?', 'error');
    }

    hideLoading();
    event.target.value = ''; // Reset file input
}

/**
 * Update file status display
 */
function updateFileStatus(filename, columns, rowCount) {
    document.getElementById('file-name').textContent = filename;
    document.querySelector('.status-indicator').classList.remove('not-loaded');
    document.querySelector('.status-indicator').classList.add('loaded');

    const columnInfo = document.getElementById('column-info');
    columnInfo.classList.remove('hidden');
    columnInfo.querySelector('.column-count').textContent = columns.length;
    columnInfo.querySelector('.row-count').textContent = rowCount.toLocaleString();
}

/**
 * Submit natural language query
 */
async function submitQuery() {
    const queryInput = document.getElementById('query-input');
    const query = queryInput.value.trim();

    if (!query) return;

    showLoading();
    hideError();
    hideResults();

    try {
        const response = await fetch(`${CONFIG.apiEndpoint}/query`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json'
            },
            body: JSON.stringify({ query: query })
        });

        const result = await response.json();

        if (result.success) {
            lastResults = result;
            displayResults(result);
            addToHistory(query);
        } else {
            showError(result.error || 'Query failed');
        }
    } catch (error) {
        console.error('Query error:', error);
        showError('Failed to process query. Is the server running?');
    }

    hideLoading();
}

/**
 * Display query results in the table
 */
function displayResults(result) {
    // Show SQL query
    document.getElementById('sql-display').textContent = result.sql_query;

    // Show result count
    document.getElementById('result-count').textContent = result.row_count.toLocaleString();

    // Build table header
    const thead = document.getElementById('results-thead');
    thead.innerHTML = '<tr>' + result.columns.map(col => `<th>${escapeHtml(col)}</th>`).join('') + '</tr>';

    // Build table body
    const tbody = document.getElementById('results-tbody');
    if (result.data.length === 0) {
        tbody.innerHTML = '<tr><td colspan="' + result.columns.length + '" style="text-align:center;">No results found</td></tr>';
    } else {
        tbody.innerHTML = result.data.map(row =>
            '<tr>' + result.columns.map(col => `<td>${escapeHtml(row[col] ?? '')}</td>`).join('') + '</tr>'
        ).join('');
    }

    // Show results section
    document.getElementById('results-content').classList.remove('hidden');
    document.getElementById('results-actions').classList.remove('hidden');
    document.getElementById('results-empty').classList.add('hidden');
}

/**
 * Insert results into Excel sheet
 */
async function insertToSheet() {
    if (!lastResults || !lastResults.data || lastResults.data.length === 0) {
        showStatus('No data to insert', 'warning');
        return;
    }

    try {
        await Excel.run(async (context) => {
            // Get active worksheet
            const sheet = context.workbook.worksheets.getActiveWorksheet();

            // Prepare data with headers
            const headers = lastResults.columns;
            const data = [headers, ...lastResults.data.map(row => headers.map(col => row[col] ?? ''))];

            // Get the currently selected cell as starting point
            const range = context.workbook.getSelectedRange();
            range.load('address');
            await context.sync();

            // Create range for data
            const startCell = range.address.split('!')[1].split(':')[0];
            const targetRange = sheet.getRange(startCell).getResizedRange(data.length - 1, data[0].length - 1);
            targetRange.values = data;

            // Format header row
            const headerRange = sheet.getRange(startCell).getResizedRange(0, headers.length - 1);
            headerRange.format.font.bold = true;
            headerRange.format.fill.color = '#4472C4';
            headerRange.format.font.color = 'white';

            await context.sync();

            showStatus(`Inserted ${lastResults.row_count} rows`, 'success');
        });
    } catch (error) {
        console.error('Insert error:', error);
        showStatus('Failed to insert data: ' + error.message, 'error');
    }
}

/**
 * Copy results to clipboard
 */
async function copyResults() {
    if (!lastResults || !lastResults.data) {
        showStatus('No data to copy', 'warning');
        return;
    }

    try {
        const headers = lastResults.columns.join('\t');
        const rows = lastResults.data.map(row =>
            lastResults.columns.map(col => row[col] ?? '').join('\t')
        ).join('\n');

        const text = headers + '\n' + rows;
        await navigator.clipboard.writeText(text);

        showStatus('Copied to clipboard', 'success');
    } catch (error) {
        console.error('Copy error:', error);
        showStatus('Failed to copy', 'error');
    }
}

/**
 * Add query to history
 */
function addToHistory(query) {
    // Remove if already exists
    queryHistory = queryHistory.filter(q => q !== query);

    // Add to front
    queryHistory.unshift(query);

    // Limit size
    if (queryHistory.length > CONFIG.maxHistoryItems) {
        queryHistory.pop();
    }

    // Save and update display
    saveHistory();
    updateHistoryDisplay();
}

/**
 * Save history to localStorage
 */
function saveHistory() {
    localStorage.setItem('queryHistory', JSON.stringify(queryHistory));
}

/**
 * Load history from localStorage
 */
function loadHistory() {
    try {
        const saved = localStorage.getItem('queryHistory');
        if (saved) {
            queryHistory = JSON.parse(saved);
            updateHistoryDisplay();
        }
    } catch (error) {
        console.error('Error loading history:', error);
    }
}

/**
 * Update history display
 */
function updateHistoryDisplay() {
    const list = document.getElementById('query-history');

    if (queryHistory.length === 0) {
        list.innerHTML = '<li class="history-empty">No queries yet</li>';
        return;
    }

    list.innerHTML = queryHistory.map(query =>
        `<li onclick="setQuery('${escapeHtml(query.replace(/'/g, "\\'"))}')">${escapeHtml(truncate(query, 50))}</li>`
    ).join('');
}

/**
 * Set query from history
 */
function setQuery(query) {
    document.getElementById('query-input').value = query;
    document.getElementById('btn-submit').disabled = false;
}

// Make setQuery available globally
window.setQuery = setQuery;

/**
 * Settings modal functions
 */
function openSettings(e) {
    e.preventDefault();
    document.getElementById('api-endpoint').value = CONFIG.apiEndpoint;
    document.getElementById('settings-modal').classList.remove('hidden');
}

function saveSettings() {
    const endpoint = document.getElementById('api-endpoint').value.trim();
    if (endpoint) {
        CONFIG.apiEndpoint = endpoint;
        localStorage.setItem('apiEndpoint', endpoint);
        checkApiConnection();
    }
    closeModal();
}

function closeModal() {
    document.getElementById('settings-modal').classList.add('hidden');
}

/**
 * UI Helper functions
 */
function showLoading() {
    document.getElementById('results-loading').classList.remove('hidden');
    document.getElementById('results-empty').classList.add('hidden');
}

function hideLoading() {
    document.getElementById('results-loading').classList.add('hidden');
}

function showError(message) {
    document.getElementById('error-message').textContent = message;
    document.getElementById('results-error').classList.remove('hidden');
    document.getElementById('results-empty').classList.add('hidden');
}

function hideError() {
    document.getElementById('results-error').classList.add('hidden');
}

function hideResults() {
    document.getElementById('results-content').classList.add('hidden');
    document.getElementById('results-actions').classList.add('hidden');
}

function showStatus(message, type = 'info') {
    const banner = document.getElementById('status-banner');
    const text = document.getElementById('status-text');

    banner.className = 'status-banner ' + type;
    text.textContent = message;
    banner.classList.remove('hidden');

    // Auto-hide after 5 seconds
    setTimeout(() => hideStatus(), 5000);
}

function hideStatus() {
    document.getElementById('status-banner').classList.add('hidden');
}

/**
 * Utility functions
 */
function escapeHtml(text) {
    if (text === null || text === undefined) return '';
    const str = String(text);
    return str
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#039;');
}

function truncate(str, maxLength) {
    if (str.length <= maxLength) return str;
    return str.substring(0, maxLength - 3) + '...';
}
