// Minimal, user-friendly script: parse Excel and output formatted text
function $(id) { return document.getElementById(id); }

function setStatus(msg) { const s = $('status'); if (s) s.textContent = msg; }

function init() {
    const uploadBtn = $('uploadBtn');
    const downloadBtn = $('downloadBtn');
    const fileInput = $('excelFile');

    if (uploadBtn) uploadBtn.addEventListener('click', handleFileUpload);
    if (downloadBtn) downloadBtn.addEventListener('click', downloadTextFile);
    if (fileInput) fileInput.addEventListener('change', () => setTimeout(handleFileUpload, 30));

    setStatus('Ready — choose an Excel file.');
}

function handleFileUpload() {
    if (typeof XLSX === 'undefined') {
        setStatus('XLSX library not loaded. Try opening via a local server.');
        return;
    }

    const fileInput = $('excelFile');
    const file = fileInput && fileInput.files && fileInput.files[0];
    const preview = $('previewText');
    const downloadBtn = $('downloadBtn');

    if (!file) {
        setStatus('Please select a file first.');
        return;
    }

    setStatus('Reading file: ' + file.name);

    const reader = new FileReader();

    reader.onload = function (e) {
        try {
            setStatus('Parsing workbook...');
            const data = e.target.result;
            const wb = XLSX.read(data, { type: 'array' });
            const first = wb.SheetNames[0];
            const sheet = wb.Sheets[first];
            // read as arrays of rows for simple indexing
            const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

            setStatus('Converting rows...');
            const text = convertRows(rows);
            preview.value = text;
            downloadBtn.disabled = text.trim().length === 0;
            setStatus('Conversion finished. Preview updated.');
        } catch (err) {
            setStatus('Error: ' + (err && err.message ? err.message : String(err)));
        }
    };

    reader.onerror = function () { setStatus('File read error'); };

    try { reader.readAsArrayBuffer(file); }
    catch (e) { reader.readAsBinaryString(file); }
}

// rows is array of arrays, columns: A=0,B=1,C=2,... we need B..N (1..13)
function padRight(s, width) {
    s = s == null ? '' : String(s);
    if (s.length >= width) return s.slice(0, width);
    return s + ' '.repeat(width - s.length);
}

function convertRows(rows) {
    // Fixed-width mapping (1-indexed positions as specified by user)
    // B (1): voyage 12
    // C (2): cntNo 19
    // D (3): status 4
    // E (4): code01 3
    // F (5): code02 3
    // G (6): size 5
    // H (7): status_code 3
    // I (8): DG 4
    // J (9): UN 4
    // K (10): TEMP 7
    // L (11): weight 6
    // M (12): POL 5
    // N (13): POD 5
    // O (14): SLPA REF 12
    // P (15): SLOT NO 7
    // Q (16): T/I 1

    const out = [];
    for (let r = 0; r < rows.length; r++) {
        const row = rows[r] || [];
        const voyage = (row[1] || '').toString().trim(); // B
        if (!voyage || /^voyage/i.test(voyage)) continue;

        const cntNo = (row[2] || '').toString().trim();       // C
        const status = (row[3] || '').toString().trim();      // D
        const code01 = (row[4] || '').toString().trim();      // E
        const code02 = (row[5] || '').toString().trim();      // F
        const size = (row[6] || '').toString().trim();        // G
        const statusCodeRaw = (row[7] || '').toString().trim(); // H
        const dg = (row[8] || '').toString().trim();          // I
        const un = (row[9] || '').toString().trim();          // J
        const temp = (row[10] || '').toString().trim();       // K
        const weight = (row[11] || '').toString().trim();     // L
        const pol = (row[12] || '').toString().trim();        // M
        const pod = (row[13] || '').toString().trim();        // N
        const slpaRef = (row[14] || '').toString().trim();    // O
        const slotNumber = (row[15] || '').toString().trim(); // P
        const ti = (row[16] || '').toString().trim();         // Q

        const voyageField = padRight(voyage, 12);
        // Replace any hyphen in CNT with space as requested
        const cntClean = (cntNo || '').replace(/-/g, ' ');
        const cntField = padRight(cntClean, 19);
        const statusField = padRight(status, 4);
        const code01Field = padRight(code01, 3);
        const code02Field = padRight(code02, 3);
        const sizeField = padRight(size, 5);

        const scRaw = (statusCodeRaw || '').toString().replace(/\s+/g, '').toUpperCase();
        let statusCodeField;
        if (scRaw.length >= 2) statusCodeField = scRaw[0] + ' ' + scRaw[1];
        else statusCodeField = padRight(scRaw, 3);

        const dgField = padRight(dg, 4);
        const unField = padRight(un, 4);
        const tempField = padRight(temp, 7);

        // Weight: if numeric, left-pad with zeros to 6 digits; otherwise keep spaces when empty
        const weightDigits = (weight || '').toString().replace(/[^0-9]/g, '');
        const weightField = weightDigits ? weightDigits.padStart(6, '0') : ' '.repeat(6);

        const polField = padRight(pol, 5);
        const podField = padRight(pod, 5);
        const slpaField = padRight(slpaRef, 12);
        const slotField = padRight(slotNumber, 7);
        const tiField = padRight(ti, 1);

        const line = voyageField + cntField + statusField + code01Field + code02Field + sizeField + statusCodeField + dgField + unField + tempField + weightField + polField + podField + slpaField + slotField + tiField;
        out.push(line);
    }
    return out.join('\n');
}

function downloadTextFile() {
    const text = $('previewText').value || '';
    if (!text.trim()) { setStatus('No content to download'); return; }
    const blob = new Blob([text], { type: 'text/plain' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = 'output.txt'; document.body.appendChild(a); a.click(); a.remove();
    URL.revokeObjectURL(url);
    setStatus('File downloaded');
}

document.addEventListener('DOMContentLoaded', init);

// Legacy conversion helpers removed — use `convertRows` to produce fixed-width output per spec.
// The previous `convertToText`, `formatLine`, and duplicate `downloadTextFile` functions were removed to avoid conflicts.
