// DOM Elements
const uploadArea = document.getElementById('uploadArea');
const fileInput = document.getElementById('fileInput');
const fileDetails = document.getElementById('fileDetails');
const fileName = document.getElementById('fileName');
const fileSize = document.getElementById('fileSize');
const removeFile = document.getElementById('removeFile');
const uploadButton = document.getElementById('uploadButton');
const progressSection = document.getElementById('progressSection');
const progressFill = document.getElementById('progressFill');
const progressText = document.getElementById('progressText');
const errorSection = document.getElementById('errorSection');
const errorMessage = document.getElementById('errorMessage');
const retryButton = document.getElementById('retryButton');
const successSection = document.getElementById('successSection');
const successMessage = document.getElementById('successMessage');
const tablesCount = document.getElementById('tablesCount');
const excelFilename = document.getElementById('excelFilename');
const downloadLink = document.getElementById('downloadLink');
const newConversion = document.getElementById('newConversion');

let selectedFile = null;

// Utility Functions
function formatFileSize(bytes) {
    if (bytes === 0) return '0 Bytes';
    const k = 1024;
    const sizes = ['Bytes', 'KB', 'MB'];
    const i = Math.floor(Math.log(bytes) / Math.log(k));
    return Math.round(bytes / Math.pow(k, i) * 100) / 100 + ' ' + sizes[i];
}

function resetUI() {
    uploadArea.style.display = 'block';
    fileDetails.style.display = 'none';
    uploadButton.style.display = 'none';
    progressSection.style.display = 'none';
    errorSection.style.display = 'none';
    successSection.style.display = 'none';
    selectedFile = null;
    fileInput.value = '';
}

function showError(message) {
    errorSection.style.display = 'block';
    errorMessage.textContent = message;
    progressSection.style.display = 'none';
    uploadButton.style.display = 'none';
}

function showSuccess(data) {
    successSection.style.display = 'block';
    successMessage.textContent = data.message;
    tablesCount.textContent = `📊 ${data.tables_count} table(s) processed`;
    excelFilename.textContent = `📄 ${data.excel_filename}`;
    downloadLink.href = data.download_url;
    
    progressSection.style.display = 'none';
    uploadArea.style.display = 'none';
    fileDetails.style.display = 'none';
}

// File Selection Handler
function handleFileSelect(file) {
    // Validate file type
    if (!file.name.toLowerCase().endsWith('.pdf')) {
        showError('Invalid file type. Please upload a PDF file.');
        return;
    }
    
    // Validate file size (10MB)
    if (file.size > 10 * 1024 * 1024) {
        showError('File size exceeds 10MB limit. Please choose a smaller file.');
        return;
    }
    
    selectedFile = file;
    
    // Update UI
    fileName.textContent = file.name;
    fileSize.textContent = formatFileSize(file.size);
    
    uploadArea.style.display = 'none';
    fileDetails.style.display = 'block';
    uploadButton.style.display = 'block';
    errorSection.style.display = 'none';
}

// Event Listeners

// Click to browse
uploadArea.addEventListener('click', () => {
    fileInput.click();
});

// File input change
fileInput.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (file) {
        handleFileSelect(file);
    }
});

// Drag and drop
uploadArea.addEventListener('dragover', (e) => {
    e.preventDefault();
    uploadArea.classList.add('drag-over');
});

uploadArea.addEventListener('dragleave', () => {
    uploadArea.classList.remove('drag-over');
});

uploadArea.addEventListener('drop', (e) => {
    e.preventDefault();
    uploadArea.classList.remove('drag-over');
    
    const file = e.dataTransfer.files[0];
    if (file) {
        // Update file input
        const dataTransfer = new DataTransfer();
        dataTransfer.items.add(file);
        fileInput.files = dataTransfer.files;
        
        handleFileSelect(file);
    }
});

// Remove file
removeFile.addEventListener('click', () => {
    resetUI();
});

// Upload button
uploadButton.addEventListener('click', async () => {
    if (!selectedFile) {
        showError('Please select a file first.');
        return;
    }
    
    // Show progress
    fileDetails.style.display = 'none';
    uploadButton.style.display = 'none';
    progressSection.style.display = 'block';
    progressFill.style.width = '30%';
    progressText.textContent = 'Uploading and processing your PDF...';
    
    // Create form data
    const formData = new FormData();
    formData.append('file', selectedFile);
    
    try {
        // Upload file
        const response = await fetch('/upload', {
            method: 'POST',
            body: formData
        });
        
        const data = await response.json();
        
        if (response.ok && data.status === 'success') {
            // Show success
            progressFill.style.width = '100%';
            progressText.textContent = 'Processing complete!';
            
            setTimeout(() => {
                showSuccess(data);
            }, 500);
        } else {
            // Show error
            showError(data.message || 'An error occurred during conversion.');
        }
    } catch (error) {
        console.error('Upload error:', error);
        showError('Network error. Please check your connection and try again.');
    }
});

// Retry button
retryButton.addEventListener('click', () => {
    resetUI();
});

// New conversion button
newConversion.addEventListener('click', () => {
    resetUI();
});

// Prevent default drag behavior on body
document.body.addEventListener('dragover', (e) => {
    e.preventDefault();
});

document.body.addEventListener('drop', (e) => {
    e.preventDefault();
});