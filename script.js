let allBingoOptions = []; 

window.onload = async function() {
    try {
        await loadExcelData();
        generateBingo(); 
    } catch (error) {
        console.error("Błąd:", error);
        document.getElementById('loading').innerText = "Błąd: " + error.message;
    }
};

async function loadExcelData() {

    const response = await fetch('./dane.xlsx');
    
    if (!response.ok) {
        throw new Error("Nie znaleziono pliku dane.xlsx. Sprawdź nazwę pliku!");
    }

    const arrayBuffer = await response.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: 'array' });
    
    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];


    const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
    

    allBingoOptions = jsonData
        .flat() 
        .map(item => String(item)) 
        .filter(item => item.trim() !== "" && item !== "undefined"); 
    

    console.log("Załadowane hasła:", allBingoOptions);

    if (allBingoOptions.length < 25) {
        alert("Za mało danych w Excelu! Znaleziono: " + allBingoOptions.length + ". Potrzeba 25.");
        return;
    }

    document.getElementById('loading').classList.add('hidden');
    document.getElementById('bingo-container').classList.remove('hidden');
}

function generateBingo() {
    if (allBingoOptions.length < 25) return;

    const container = document.getElementById('bingo-container');
    container.innerHTML = ''; 


    const shuffled = [...allBingoOptions];
    for (let i = shuffled.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [shuffled[i], shuffled[j]] = [shuffled[j], shuffled[i]];
    }

    const selectedItems = shuffled.slice(0, 25);

    selectedItems.forEach(text => {
        const cell = document.createElement('div');
        cell.classList.add('bingo-cell');
        cell.innerText = text; 
        
        cell.addEventListener('click', () => {
            cell.classList.toggle('active');
        });

        container.appendChild(cell);
    });
}