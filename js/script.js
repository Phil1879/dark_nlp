var gk_isXlsx = false;
var gk_xlsxFileLookup = {};
var gk_fileData = {};
function filledCell(cell) {
    return cell !== '' && cell != null;
}
function loadFileData(filename) {
if (gk_isXlsx && gk_xlsxFileLookup[filename]) {
    try {
        var workbook = XLSX.read(gk_fileData[filename], { type: 'base64' });
        var firstSheetName = workbook.SheetNames[0];
        var worksheet = workbook.Sheets[firstSheetName];

        // Convert sheet to JSON to filter blank rows
        var jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, blankrows: false, defval: '' });
        // Filter out blank rows (rows where all cells are empty, null, or undefined)
        var filteredData = jsonData.filter(row => row.some(filledCell));

        // Heuristic to find the header row by ignoring rows with fewer filled cells than the next row
        var headerRowIndex = filteredData.findIndex((row, index) =>
            row.filter(filledCell).length >= filteredData[index + 1]?.filter(filledCell).length
        );
        // Fallback
        if (headerRowIndex === -1 || headerRowIndex > 25) {
            headerRowIndex = 0;
        }

        // Convert filtered JSON back to CSV
        var csv = XLSX.utils.aoa_to_sheet(filteredData.slice(headerRowIndex)); // Create a new sheet from filtered array of arrays
        csv = XLSX.utils.sheet_to_csv(csv, { header: 1 });
        return csv;
    } catch (e) {
        console.error(e);
        return "";
    }
}
return gk_fileData[filename] || "";
}    
    // Language toggle
function setLanguage(lang) {
    document.getElementById('content-ru').style.display = lang === 'ru' ? 'block' : 'none';
    document.getElementById('content-uk').style.display = lang === 'uk' ? 'block' : 'none';
    document.querySelectorAll('.lang-button').forEach(btn => {
    btn.classList.toggle('active', btn.textContent.toLowerCase().includes(lang));
    });
    document.documentElement.lang = lang;
    // Reset carousel position when language changes
    currentIndex['ru'] = 0;
    currentIndex['uk'] = 0;
    updateCarousel('ru');
    updateCarousel('uk');
}

// Modal functions
function openModal(modalId) {
    document.getElementById(modalId).style.display = "block";
}

function closeModal(modalId) {
    document.getElementById(modalId).style.display = "none";
}

// Close modal when clicking outside
window.onclick = function(event) {
    if (event.target.classList.contains('modal')) {
    event.target.style.display = "none";
    }
}

// Smooth scroll for anchor links
document.querySelectorAll('a[href^="#"]').forEach(anchor => {
    anchor.addEventListener('click', function (e) {
    e.preventDefault();
    document.querySelector(this.getAttribute('href')).scrollIntoView({
        behavior: 'smooth'
    });
    });
});

// Carousel functionality
let currentIndex = { 'ru': 0, 'uk': 0 };
function moveCarousel(lang, direction) {
    const carousel = document.getElementById(`carousel-${lang}`);
    const items = carousel.querySelectorAll('.carousel-item');
    const totalItems = items.length;
    currentIndex[lang] = (currentIndex[lang] + direction + totalItems) % totalItems;
    updateCarousel(lang);
}

function updateCarousel(lang) {
    const carousel = document.getElementById(`carousel-${lang}`);
    const transformValue = -currentIndex[lang] * 100;
    carousel.style.transform = `translateX(${transformValue}%)`;
}

// Auto-slide every 5 seconds
setInterval(() => {
    moveCarousel('ru', 1);
    moveCarousel('uk', 1);
}, 5000);