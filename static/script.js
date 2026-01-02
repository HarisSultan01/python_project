const uploadCard = document.querySelector('.upload-card');
const fileInput = document.getElementById('docx-files');
const selectedFilesContainer = document.getElementById('selected-files');

// Display selected file
function displayFiles(files) {
    selectedFilesContainer.innerHTML = '';
    if (files.length === 0) return;

    const ul = document.createElement('ul');
    for (let i = 0; i < files.length; i++) {
        const li = document.createElement('li');
        li.textContent = files[i].name;
        ul.appendChild(li);
    }
    selectedFilesContainer.appendChild(ul);
}

// Drag & Drop
uploadCard.addEventListener('dragover', e => {
    e.preventDefault();
    uploadCard.style.background = '#d6eaf8';
});

uploadCard.addEventListener('dragleave', e => {
    e.preventDefault();
    uploadCard.style.background = '#ecf0f1';
});

uploadCard.addEventListener('drop', e => {
    e.preventDefault();
    uploadCard.style.background = '#ecf0f1';
    fileInput.files = e.dataTransfer.files;
    displayFiles(fileInput.files);
});

// File selection via dialog
fileInput.addEventListener('change', () => {
    displayFiles(fileInput.files);
});
