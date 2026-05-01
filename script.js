
// ========== STATE ==========
let S = {
step: 1,
    wbA: null, wbB: null,
    dataA: null, dataB: null,
    headersA: [], headersB: [],
    sheetsA: [], sheetsB: [],
    fileA: null, fileB: null,
    mappings: [],
    diffRows: [],
    mergedData: null,
    filterMode: 'all',
    mapCounter: 0
};

// ========== NAV ==========
function go(n) {
    if (n > 1 && (!S.fileA || !S.fileB)) return;
    if (n > 3 && S.mappings.length === 0) { alert('Please add at least one column mapping.'); return; }
    S.step = n;
    document.querySelectorAll('.panel').forEach((p,i) => p.classList.toggle('active', i+1===n));
    document.querySelectorAll('.step-node').forEach((p,i) => {
        p.classList.remove('active');
        if (i+1 === n) p.classList.add('active');
        const sc = document.getElementById('sc'+(i+1));
        if (i+1 < n) { p.classList.add('done'); sc.textContent = ''; }
        else if (i+1 > n) { p.classList.remove('done'); sc.textContent = i+1; }
    });
    if (n === 4) startDiff();
    if (n === 5) buildSummary5();
}

// ========== FILE UPLOAD ==========
function triggerFile(w) { document.getElementById('f'+w).click(); }
function dov(e,w) { e.preventDefault(); document.getElementById('zone'+w).classList.add('drag-over'); }
function dlv(w) { document.getElementById('zone'+w).classList.remove('drag-over'); }
function drop(e,w) { e.preventDefault(); dlv(w); const f=e.dataTransfer.files[0]; if(f) processFile(w,f); }
function onFile(w,inp) { if(inp.files[0]) processFile(w,inp.files[0]); }

function processFile(w, file) {
    const reader = new FileReader();
    reader.onload = e => {
        try {
        const wb = XLSX.read(e.target.result, {type:'array'});
        const sheets = wb.SheetNames;
        const ws = wb.Sheets[sheets[0]];
        const data = XLSX.utils.sheet_to_json(ws, {header:1, defval:''});
        const headers = (data[0]||[]).map(String);
        if (w==='A') {
            S.wbA=wb; S.dataA=data; S.headersA=headers; S.sheetsA=sheets; S.fileA=file;
            markDone('A', file.name, (data.length-1).toLocaleString()+' rows · '+sheets.length+' sheet(s)');
            fillSheetsKeys('A');
        } else {
            S.wbB=wb; S.dataB=data; S.headersB=headers; S.sheetsB=sheets; S.fileB=file;
            markDone('B', file.name, (data.length-1).toLocaleString()+' rows · '+sheets.length+' sheet(s)');
            fillSheetsKeys('B');
        }
        if (S.fileA && S.fileB) document.getElementById('next1').disabled = false;
        } catch(err) { alert('Cannot read file: '+err.message); }
    };
    reader.readAsArrayBuffer(file);
}

function markDone(w, name, info) {
    document.getElementById('zone'+w).classList.add('has-file');
    document.getElementById('meta'+w).textContent = name+' — '+info;
    document.getElementById('p'+w).textContent = w==='A'
        ? 'Loaded. Your live file is safe — it will NOT be modified.'
        : 'Loaded. Values from here will be looked up into A.';
}

function fillSheetsKeys(w) {
    const sheets = w==='A' ? S.sheetsA : S.sheetsB;
    const headers = w==='A' ? S.headersA : S.headersB;
    const ss = document.getElementById('s'+w);
    const ks = document.getElementById('k'+w);
    ss.innerHTML = sheets.map((s,i)=>`<option value="${i}">${s}</option>`).join('');
    ks.innerHTML = headers.map((h,i)=>`<option value="${i}">${h||'Column '+(i+1)}</option>`).join('');
    ss.onchange = () => reloadSheet(w);
}

function reloadSheet(w) {
    const wb = w==='A' ? S.wbA : S.wbB;
    const sheets = w==='A' ? S.sheetsA : S.sheetsB;
    const idx = parseInt(document.getElementById('s'+w).value);
    const ws = wb.Sheets[sheets[idx]];
    const data = XLSX.utils.sheet_to_json(ws, {header:1, defval:''});
    const headers = (data[0]||[]).map(String);
    if (w==='A') { S.dataA=data; S.headersA=headers; }
    else { S.dataB=data; S.headersB=headers; }
    const ks = document.getElementById('k'+w);
    ks.innerHTML = headers.map((h,i)=>`<option value="${i}">${h||'Column '+(i+1)}</option>`).join('');
    refreshMapSelects();
}

// ========== MAPPINGS ==========
function addMap() {
    const id = ++S.mapCounter;
    const tr = document.createElement('tr');
    tr.className = 'map-row';
    tr.id = 'mr-'+id;
    const bOpts = S.headersB.map((h,i)=>`<option value="${i}">${h||'Column '+(i+1)}</option>`).join('');
    const aOpts = S.headersA.map((h,i)=>`<option value="${i}">${h||'Column '+(i+1)}</option>`).join('');
    tr.innerHTML = `
        <td><select class="sel-b">${bOpts}</select></td>
        <td class="map-arrow">→</td>
        <td><select class="sel-a">${aOpts}</select></td>
        <td><button class="map-del" onclick="delMap(${id})">×</button></td>
    `;
    document.getElementById('mapBody').appendChild(tr);
    syncMaps();
}

function delMap(id) {
    const el = document.getElementById('mr-'+id);
    if (el) el.remove();
    syncMaps();
}

function syncMaps() {
    S.mappings = Array.from(document.querySelectorAll('.map-row')).map(r=>({
        bIdx: parseInt(r.querySelector('.sel-b').value),
        aIdx: parseInt(r.querySelector('.sel-a').value)
    }));
    const n = S.mappings.length;
    document.getElementById('mapCount').textContent = n+' mapping'+(n===1?'':'s');
    }
    document.addEventListener('change', e => {
    if (e.target.classList.contains('sel-a')||e.target.classList.contains('sel-b')) syncMaps();
});

function refreshMapSelects() {
    document.querySelectorAll('.sel-b').forEach(s=>{
        const v=s.value;
        s.innerHTML = S.headersB.map((h,i)=>`<option value="${i}" ${i==v?'selected':''}>${h||'Column '+(i+1)}</option>`).join('');
    });
    document.querySelectorAll('.sel-a').forEach(s=>{
        const v=s.value;
        s.innerHTML = S.headersA.map((h,i)=>`<option value="${i}" ${i==v?'selected':''}>${h||'Column '+(i+1)}</option>`).join('');
    });
}

// ========== FORMULA PREVIEW ==========
function colLetter(idx) {
    let l='',n=idx+1;
    while(n>0){l=String.fromCharCode(64+(n%26||26))+l;n=Math.floor((n-1)/26);}
    return l;
}

function showFormula() {
    syncMaps();
    if (!S.mappings.length) { alert('Add a mapping first.'); return; }
    const kAc = colLetter(parseInt(document.getElementById('kA').value));
    const kBc = colLetter(parseInt(document.getElementById('kB').value));
    const shBn = S.sheetsB[parseInt(document.getElementById('sB').value)];
    const bR = S.dataB ? S.dataB.length : 10001;
    const lines = S.mappings.map(m=>{
        const rc = colLetter(m.bIdx);
        const dh = S.headersA[m.aIdx]||'Col '+(m.aIdx+1);
        return `[→ ${dh}]\n=XLOOKUP(${kAc}2,'[ExcelB.xlsx]${shBn}'!$${kBc}$2:$${kBc}$${bR},'[ExcelB.xlsx]${shBn}'!$${rc}$2:$${rc}$${bR},"",0)`;
    });
    document.getElementById('formulaText').textContent = lines.join('\n\n');
    document.getElementById('formulaPreviewBox').style.display = 'block';
}

// ========== DIFF ENGINE ==========
function runDiff() {
    // Ensure mappings are up-to-date
    syncMaps();

    // Basic validation
    if (!S.fileA || !S.fileB) {
        alert('Please upload both Excel A and Excel B.');
        return;
    }

    if (!S.mappings.length) {
        alert('Please add at least one column mapping.');
        return;
    }

    const kA = document.getElementById('kA').value;
    const kB = document.getElementById('kB').value;

    if (kA === '' || kB === '') {
        alert('Please select key columns for both files.');
        return;
    }

    // Optional UX polish: scroll to top before switching
    window.scrollTo({ top: 0, behavior: 'smooth' });

    // Move to Step 4 (this automatically calls startDiff())
    go(4);
}
async function startDiff() {
    syncMaps();
    const prog = document.getElementById('prog');
    const diffContent = document.getElementById('diffContent');
    prog.classList.add('on');
    diffContent.style.display = 'none';
    S.diffRows = [];

    await tick();

    setProg(10, 'Reading Excel B lookup data...');
    await tick();

    const kAIdx = parseInt(document.getElementById('kA').value);
    const kBIdx = parseInt(document.getElementById('kB').value);
    const shAName = S.sheetsA[parseInt(document.getElementById('sA').value)];
    const shBName = S.sheetsB[parseInt(document.getElementById('sB').value)];

    const wsA = S.wbA.Sheets[shAName];
    const wsB = S.wbB.Sheets[shBName];
    const aData = XLSX.utils.sheet_to_json(wsA, {header:1, defval:''});
    const bData = XLSX.utils.sheet_to_json(wsB, {header:1, defval:''});

    setProg(25, 'Building lookup index...');
    await tick();

    const lookupMap = new Map();
    for (let i=1; i<bData.length; i++) {
        const key = String(bData[i][kBIdx]??'').trim().toLowerCase();
        if (key) lookupMap.set(key, bData[i]);
    }

    setProg(40, 'Comparing cells...');
    await tick();

    const mergedData = aData.map(r=>[...r]);
    const diffRows = [];
    const chunkSize = 300;

    for (let i=1; i<aData.length; i+=chunkSize) {
        const end = Math.min(i+chunkSize, aData.length);
        for (let r=i; r<end; r++) {
            const keyVal = String(aData[r][kAIdx]??'').trim();
            const keyLow = keyVal.toLowerCase();
            const bRow = lookupMap.get(keyLow);
            if (!bRow) {
                diffRows.push({ rowNum: r+1, key: keyVal, status:'nomatch', col:null, oldVal:null, newVal:null });
                continue;
            }
            let anyChange = false;
            S.mappings.forEach(m => {
                const oldVal = String(aData[r][m.aIdx]??'');
                const newVal = String(bRow[m.bIdx]??'');
                mergedData[r][m.aIdx] = bRow[m.bIdx]??'';
                const changed = oldVal.trim() !== newVal.trim();
                if (changed) anyChange = true;
                diffRows.push({
                rowNum: r+1,
                key: keyVal,
                status: changed ? 'changed' : 'nochange',
                col: S.headersA[m.aIdx]||'Col '+(m.aIdx+1),
                oldVal,
                newVal
                });
            });
        }
        const pct = 40 + Math.round(((i+chunkSize)/aData.length)*50);
        setProg(Math.min(pct,90), `Comparing rows... ${Math.min(i+chunkSize,aData.length-1).toLocaleString()} / ${(aData.length-1).toLocaleString()}`);
        await tick();
    }

    S.diffRows = diffRows;
    S.mergedData = mergedData;
    S.mergedSheetName = shAName;

    setProg(100, 'Done!');
    await tick();

    prog.classList.remove('on');
    diffContent.style.display = 'block';
    renderDiff();
}

function setProg(pct, label) {
    document.getElementById('progFill').style.width = pct+'%';
    document.getElementById('progText').textContent = label;
}

let currentFilter = 'all';
let currentSearch = '';

function setFilter(mode, btn) {
    currentFilter = mode;
    document.querySelectorAll('.filter-tab').forEach(t=>t.classList.remove('active'));
    btn.classList.add('active');
    renderDiff();
}

function filterDiff() {
    currentSearch = document.getElementById('searchInput').value.toLowerCase();
    renderDiff();
}

function renderDiff() {
    const rows = S.diffRows.filter(r => {
        if (currentFilter !== 'all' && r.status !== currentFilter) return false;
        if (currentSearch && !r.key.toLowerCase().includes(currentSearch)) return false;
        return true;
    });

    // Summary badges
    const total = S.diffRows.length;
    const changed = S.diffRows.filter(r=>r.status==='changed').length;
    const nochange = S.diffRows.filter(r=>r.status==='nochange').length;
    const nomatch = S.diffRows.filter(r=>r.status==='nomatch').length;

    document.getElementById('diffSummary').innerHTML = `
        <div class="diff-badge total">📊 ${total.toLocaleString()} total checks</div>
        <div class="diff-badge changed">⚡ ${changed.toLocaleString()} cells will change</div>
        <div class="diff-badge nochange">✓ ${nochange.toLocaleString()} already up-to-date</div>
        ${nomatch ? `<div class="diff-badge nomatch">⚠ ${nomatch.toLocaleString()} no match in B</div>` : ''}
    `;

    const tbody = document.getElementById('diffBody');

    if (rows.length === 0) {
        tbody.innerHTML = `<tr><td colspan="6"><div class="empty-state">No rows match the current filter.</div></td></tr>`;
        return;
    }

    // Limit render to 500 rows for performance
    const displayRows = rows.slice(0, 500);
    tbody.innerHTML = displayRows.map(r => {
        if (r.status === 'nomatch') {
        return `<tr class="no-match-row">
            <td><span class="row-num">${r.rowNum}</span></td>
            <td><span class="row-key">${esc(r.key)}</span></td>
            <td colspan="3" style="color:var(--text3);font-size:11px;font-style:italic">Key not found in Excel B</td>
            <td><span class="no-match-badge">NO MATCH</span></td>
        </tr>`;
        }
        const statusBadge = r.status === 'changed'
        ? `<span style="font-family:'IBM Plex Mono',monospace;font-size:10px;color:var(--amber);background:var(--amber-dim);padding:2px 8px;border-radius:3px;border:1px solid rgba(183,119,13,0.2)">CHANGED</span>`
        : `<span style="font-family:'IBM Plex Mono',monospace;font-size:10px;color:var(--green);background:var(--green-dim);padding:2px 8px;border-radius:3px;border:1px solid rgba(30,132,73,0.15)">SAME</span>`;
        return `<tr>
        <td><span class="row-num">${r.rowNum}</span></td>
        <td><span class="row-key" title="${esc(r.key)}">${esc(r.key)}</span></td>
        <td><span class="col-name-badge">${esc(r.col)}</span></td>
        <td><span class="cell-old" title="${esc(r.oldVal)}">${esc(r.oldVal)||'<em style="opacity:0.4">empty</em>'}</span></td>
        <td><span class="cell-new" title="${esc(r.newVal)}">${esc(r.newVal)||'<em style="opacity:0.4">empty</em>'}</span></td>
        <td>${statusBadge}</td>
        </tr>`;
    }).join('');

    if (rows.length > 500) {
        tbody.innerHTML += `<tr><td colspan="6" style="text-align:center;padding:12px;font-family:'IBM Plex Mono',monospace;font-size:10px;color:var(--text3)">Showing 500 of ${rows.length.toLocaleString()} rows. Download the report to see all.</td></tr>`;
    }
}

function esc(s) {
    if (s===null||s===undefined) return '';
    return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}

// ========== DOWNLOADS ==========
function downloadDiffReport() {
    const changed = S.diffRows.filter(r=>r.status==='changed');
    const nomatch = S.diffRows.filter(r=>r.status==='nomatch');

    const wb = XLSX.utils.book_new();

    // Sheet 1: Changes
    const changesData = [['Row #','Key Value','Column in A','Current Value (A)','New Value from B','Status']];
    S.diffRows.filter(r=>r.status!=='nomatch').forEach(r=>{
        changesData.push([r.rowNum, r.key, r.col, r.oldVal, r.newVal, r.status==='changed'?'WILL CHANGE':'NO CHANGE']);
    });
    const ws1 = XLSX.utils.aoa_to_sheet(changesData);
    XLSX.utils.book_append_sheet(wb, ws1, 'Cell Changes');

    // Sheet 2: No Match
    if (nomatch.length) {
        const nmData = [['Row #','Key Value (in A)','Note']];
        nomatch.forEach(r=>nmData.push([r.rowNum, r.key, 'This key was not found in Excel B']));
        const ws2 = XLSX.utils.aoa_to_sheet(nmData);
        XLSX.utils.book_append_sheet(wb, ws2, 'No Match Rows');
    }

    // Sheet 3: Summary
    const changed2 = S.diffRows.filter(r=>r.status==='changed').length;
    const nochange = S.diffRows.filter(r=>r.status==='nochange').length;
    const nm = S.diffRows.filter(r=>r.status==='nomatch').length;
    const sumData = [
        ['DIFF SUMMARY',''],
        ['Generated at', new Date().toLocaleString()],
        ['',''],
        ['Total cell checks', S.diffRows.length],
        ['Cells that will change', changed2],
        ['Cells already up-to-date', nochange],
        ['Rows with no match in B', nm],
    ];
    const ws3 = XLSX.utils.aoa_to_sheet(sumData);
    XLSX.utils.book_append_sheet(wb, ws3, 'Summary');

    XLSX.writeFile(wb, 'ExcelA_DiffReport_'+datestamp()+'.xlsx');
}

function downloadMerged() {
    if (!S.mergedData) return;
    const ws = XLSX.utils.aoa_to_sheet(S.mergedData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, S.mergedSheetName||'Sheet1');
    XLSX.writeFile(wb, 'ExcelA_MERGED_'+datestamp()+'.xlsx');
}

function datestamp() {
    const d = new Date();
    return d.getFullYear()+''+pad(d.getMonth()+1)+''+pad(d.getDate())+'_'+pad(d.getHours())+pad(d.getMinutes());
}
function pad(n) { return String(n).padStart(2,'0'); }
function tick() { return new Promise(r=>setTimeout(r,30)); }

// ========== RESET ==========
function resetAll() {
    S = { step:1, wbA:null,wbB:null,dataA:null,dataB:null,headersA:[],headersB:[],sheetsA:[],sheetsB:[],fileA:null,fileB:null,mappings:[],diffRows:[],mergedData:null,filterMode:'all',mapCounter:0 };
    ['A','B'].forEach(w=>{
        document.getElementById('zone'+w).classList.remove('has-file','drag-over');
        document.getElementById('meta'+w).textContent='';
        document.getElementById('f'+w).value='';
        document.getElementById('p'+w).textContent = w==='A'
        ? 'Your main live file. This file will NOT be modified.'
        : 'Your reference file containing the updated values.';
    });
    document.getElementById('mapBody').innerHTML='';
    document.getElementById('mapCount').textContent='0 mappings';
    document.getElementById('formulaPreviewBox').style.display='none';
    document.getElementById('diffContent').style.display='none';
    document.getElementById('prog').classList.remove('on');
    document.getElementById('progFill').style.width='0%';
    document.getElementById('next1').disabled=true;
    currentFilter='all'; currentSearch='';
    go(1);
}
