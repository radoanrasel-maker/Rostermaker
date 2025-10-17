document.addEventListener('DOMContentLoaded', function() {
    let creatorName = "N/A";
    let loadedFile = null;

    document.getElementById('enterButton').addEventListener('click', (event) => {
        const nameInput = document.getElementById('creatorName').value;
        if (nameInput.trim() === '') {
            alert('Please enter a creator name.');
            event.preventDefault(); 
        } else {
            creatorName = nameInput.trim();
        }
    });

    document.getElementById('createRosterBtn').addEventListener('click', generateResultContent);
    document.getElementById('unifiedGenerateBtn').addEventListener('click', () => {
        if (document.getElementById('flstData').value.trim() === '') return alert('Caution: Please paste the flight data.');
        if (!loadedFile) return alert('Caution: Please upload the Duty Plan XLSX file.');
        processData();
        processExcel();
    });

    document.getElementById('rosterBody').addEventListener('click', (e) => {
        if (e.target.classList.contains('btn-add')) addManualRow(e.target);
        if (e.target.classList.contains('btn-delete')) e.target.closest('tr').remove();
    });
    document.getElementById('rosterBody').addEventListener('input', (e) => {
        if(e.target.dataset.type === 'time-format') autoFormatTime(e.target);
        if(e.target.dataset.type === 'flight-number-input') updateTrimMan(e.target);
    });

    document.getElementById('fileInput').addEventListener('change', handleFileSelect);
    document.getElementById('savePdfBtn').addEventListener('click', saveAndDownloadPDF);

    function generateResultContent() {
        const resultContainer = document.getElementById('resultContainer');
        const date = document.getElementById('rosterDate').value;
        const sessionValue = document.getElementById('shiftSelector').value;
        const sessionTitle = sessionValue + " DUTY ROSTER";
        resultContainer.innerHTML = `
            <div class="pdf-header"><h1>CSD DUTY ROSTER</h1><p>Date: ${date} | Created By: ${creatorName}</p><h3>${sessionTitle}</h3></div>
            <div class="final-roster-grid">
                <div class="flight-duty-column" id="dutyRosterResult"></div>
                <div class="domestic-assignments-column assignments-column" id="domesticAssignmentsResult"></div>
                <div class="international-assignments-column assignments-column" id="internationalAssignmentsResult"></div>
            </div>`;
        const dutyRosterTable = document.querySelector('#dutyRosterGenerator .roster-table').cloneNode(true);
        dutyRosterTable.querySelectorAll('th:first-child, td:first-child, th:last-child, td:last-child').forEach(el => el.style.display = 'none');
        dutyRosterTable.querySelectorAll('td').forEach(cell => {
            const input = cell.querySelector('input');
            if (input) cell.innerHTML = input.value;
        });
        resultContainer.querySelector('#dutyRosterResult').appendChild(dutyRosterTable);
        const domesticContainer = resultContainer.querySelector('#domesticAssignmentsResult');
        domesticContainer.innerHTML = `<div class="result-section-title">DOMESTIC ASSIGNMENT</div>`;
        transferData('domGrid', domesticContainer);
        const internationalContainer = resultContainer.querySelector('#internationalAssignmentsResult');
        internationalContainer.innerHTML = `<div class="result-section-title">INTERNATIONAL ASSIGNMENT</div>`;
        transferData('intGrid', internationalContainer);
    }

    function transferData(gridId, targetContainer) {
        const grid = document.getElementById(gridId);
        Array.from(grid.children).forEach(cardNode => {
            const titleText = cardNode.querySelector('.pos-title')?.textContent;
            if (!titleText) return;
            const pdfCard = document.createElement('div');
            pdfCard.className = 'pdf-card';
            pdfCard.innerHTML = `<div class="pdf-pos-title">${titleText}</div>`;
            let hasNames = false;
            cardNode.querySelectorAll('.name-item input').forEach(inputNode => {
                const nameValue = inputNode.value;
                if (nameValue) {
                    hasNames = true;
                    const isSupervisor = inputNode.parentElement.querySelector('.sup-badge');
                    const pdfName = document.createElement('div');
                    pdfName.className = 'pdf-name';
                    pdfName.innerHTML = isSupervisor ? `<strong>${nameValue}</strong> (S)` : nameValue;
                    if(isSupervisor) pdfName.classList.add('pdf-supervisor');
                    pdfCard.appendChild(pdfName);
                }
            });
            if (hasNames) targetContainer.appendChild(pdfCard);
        });
    }

    // --- *** FIXED PDF FUNCTION FOR SINGLE PAGE OUTPUT *** ---
    function saveAndDownloadPDF() {
        const saveButton = document.getElementById('savePdfBtn');
        const resultContainer = document.getElementById('resultContainer');
        const date = document.getElementById('rosterDate').value || new Date().toISOString().slice(0, 10);

        saveButton.textContent = 'Generating...';
        saveButton.disabled = true;

        const options = {
            margin: 0.25, // Reduced margin for more space
            filename: `Duty_Roster_${date}.pdf`,
            image: { type: 'jpeg', quality: 0.98 },
            html2canvas: { scale: 2.5, useCORS: true },
            jsPDF: { unit: 'in', format: 'a4', orientation: 'landscape' }
        };
        
        // Use a short timeout to ensure the browser has rendered the page before capturing
        setTimeout(() => {
            html2pdf().from(resultContainer).set(options).save().then(() => {
                saveButton.textContent = 'Save and Download';
                saveButton.disabled = false;
            }).catch((error) => {
                console.error("PDF generation failed:", error);
                alert("Sorry, there was an error creating the PDF.");
                saveButton.textContent = 'Save and Download';
                saveButton.disabled = false;
            });
        }, 200); // Increased delay slightly to be safe
    }

    const domesticAirports = ['CGP', 'CXB', 'ZYL', 'SPD', 'JSR', 'RJH', 'DAC'];
    const flightDurations = { byFlightNumber:{'BS-145':55,'BS-318':235}, bySector:{'CGP':55,'CXB':65,'CCU':60,'KUL':240} };
    document.getElementById('rosterDate').valueAsDate = new Date();

    function getFlightDuration(flt, sec) { return flightDurations.byFlightNumber[flt] || flightDurations.bySector[sec] || 0; }
    function calculateArrivalTime(time, duration) {
        if (!time.includes(':')) return time;
        const [h, m] = time.split(':').map(Number);
        const totalMins = h * 60 + m + duration;
        return `${String(Math.floor(totalMins / 60) % 24).padStart(2, '0')}:${String(totalMins % 60).padStart(2, '0')}`;
    }

    function processData() {
        const rawData = document.getElementById('flstData').value.toUpperCase();
        const shift = document.getElementById('shiftSelector').value;
        const rosterBody = document.getElementById('rosterBody');
        rosterBody.innerHTML = '';
        let flights = [];
        rawData.trim().split('\n').forEach(line => {
            const parts = line.trim().split(/\s+/);
            if (parts.length > 10 && parts[1] === 'BS') {
                const fltNum = `BS-${parts[2]}`, origin = parts[3], dest = parts[4];
                if (!domesticAirports.includes(origin) && dest === 'CGP') return;
                let time = parts[6], secToDisplay = (dest === 'DAC') ? origin : dest;
                if (dest === 'DAC') time = calculateArrivalTime(time, getFlightDuration(fltNum, origin));
                const timeNumeric = parseInt(time.replace(':', ''), 10);
                const show = (shift === 'ALL') || (shift === 'MORNING' && timeNumeric <= 1430) || (shift === 'EVENING' && timeNumeric >= 1400);
                if (show) flights.push({ parts, flightNumber: fltNum, displayTime: time, timeNumeric, sectorToDisplay: secToDisplay });
            }
        });
        flights.sort((a, b) => a.timeNumeric - b.timeNumeric).forEach(f => {
            const isEven = parseInt(f.parts[2], 10) % 2 === 0;
            const newRow = rosterBody.insertRow();
            if (parseInt(f.displayTime.split(':')[0]) < 7) newRow.classList.add('early-morning-flight');
            newRow.innerHTML = `<td><button class="btn-add">+</button></td><td><input type="text" placeholder="BAY"></td><td>${f.parts[f.parts.length - 1]}</td><td>${f.flightNumber}</td><td><input type="text" value="${f.displayTime}" data-type="time-format"></td><td>${f.sectorToDisplay}</td><td><input type="text" value="${f.parts[10]}"></td>${isEven ? '<td style="text-align:center;color:#888;">N/A</td>' : '<td><input type="text" placeholder="TRIM MAN"></td>'}<td><input type="text" placeholder="GOLF 7"></td><td><button class="btn-delete">X</button></td>`;
        });
    }

    function addManualRow(btn) {
        const newRow = document.createElement('tr');
        newRow.innerHTML = `<td><button class="btn-add">+</button></td><td><input type="text" p="BAY"></td><td><input type="text" p="PAX"></td><td><div class="prefixed-input"><span>BS-</span><input type="text" data-type="flight-number-input"></div></td><td><input type="text" p="HH:MM" data-type="time-format"></td><td><input type="text" p="SEC"></td><td><div class="prefixed-input"><span>S2-</span><input type="text"></div></td><td class="trim-man-cell"><input type="text" p="TRIM MAN"></td><td><input type="text" p="GOLF 7"></td><td><button class="btn-delete">X</button></td>`;
        btn.closest('tr').after(newRow);
    }

    function updateTrimMan(input) {
        const cell = input.closest('tr').querySelector('.trim-man-cell');
        if (!cell) return;
        const isEven = parseInt(input.value, 10) % 2 === 0;
        if (!isNaN(isEven) && isEven) { cell.innerHTML = 'N/A'; cell.style.cssText = 'text-align:center;color:#888;';
        } else if (!cell.querySelector('input')) { cell.innerHTML = '<input type="text" placeholder="TRIM MAN">'; cell.style.cssText = ''; }
    }
    function autoFormatTime(input) {
        let val = input.value.replace(/[^0-9]/g, '').slice(0, 4);
        if (val.length > 2) val = `${val.slice(0, 2)}:${val.slice(2)}`;
        input.value = val;
    }

    function handleFileSelect(e) {
        loadedFile = e.target.files[0];
        document.getElementById('uploadStatus').textContent = loadedFile ? `'${loadedFile.name}' selected.` : 'No file selected.';
    }

    async function processExcel() {
        const statusEl = document.getElementById('uploadStatus');
        if (!loadedFile) return;
        statusEl.textContent = 'Processing...';
        try {
            const data = await loadedFile.arrayBuffer();
            const workbook = XLSX.read(data);
            const worksheet = workbook.Sheets[workbook.SheetNames[0]];
            const allRows = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
            const parseCols = (start, end) => allRows[0].slice(start, end+1).map((title, i) => ({ title, supervisor: (allRows[1] && allRows[1][start+i]) || null, staff: allRows.slice(2, 13).map(r => r[start+i]).filter(Boolean) })).filter(p => p.title);
            populateGrids({ domestic: parseCols(0, 9), international: parseCols(10, 21) });
            statusEl.textContent = `Generated successfully from '${loadedFile.name}'.`;
        } catch (err) { console.error("Excel Error:", err); statusEl.textContent = 'Error parsing file.'; }
    }

    function populateGrids({ domestic, international }) {
        const domGrid = document.getElementById('domGrid');
        const intGrid = document.getElementById('intGrid');
        domGrid.innerHTML = ''; intGrid.innerHTML = '';
        domestic.forEach(pos => domGrid.appendChild(createPositionCard(pos)));
        international.forEach(pos => intGrid.appendChild(createPositionCard(pos)));
    }

    function createPositionCard({ title, supervisor, staff }) {
        const card = document.createElement('div'); card.className = 'position-card';
        card.innerHTML = `<div class="pos-title">${title}</div><div class="names"></div>`;
        const namesContainer = card.querySelector('.names');
        if (supervisor) namesContainer.innerHTML += `<div class="name-item"><span class="sup-badge">S</span><input type="text" value="${supervisor}"></div>`;
        staff.forEach(s => namesContainer.innerHTML += `<div class="name-item"><input type="text" value="${s}"></div>`);
        return card;
    }
});