// ================================================================
//  CEK SESSION VIA API (pakai cookie)
// ================================================================
async function checkSession() {
    try {
        const r = await fetch('/api/auth/status');
        const data = await r.json();
        if (!data.loggedIn) {
            window.location.href = '/';
        }
    } catch (e) {
        window.location.href = '/';
    }
}

// Jalankan pengecekan
checkSession();

// ================================================================
//  GLOBAL STATE
// ================================================================
let usernameList = [];
let historyData = [];
let transaksiData = [];
let historyIndex = {};
let turnoverIndex = {};
let finalResult = [];
let idleTimer = 600;
let idleInterval = null;
let clearIntervalTimer = null;

// ================================================================
//  TIMER & IDLE LOGOUT
// ================================================================
function resetIdleTimer() {
    idleTimer = 600;
    updateIdleDisplay();
}

function updateIdleDisplay() {
    const mins = Math.floor(idleTimer / 60);
    const secs = idleTimer % 60;
    const el = document.getElementById('idleTimer');
    if (el) el.textContent = `⏳ ${String(mins).padStart(2, '0')}:${String(secs).padStart(2, '0')}`;
}

function startTimers() {
    document.addEventListener('click', resetIdleTimer);
    document.addEventListener('keydown', resetIdleTimer);
    document.addEventListener('scroll', resetIdleTimer);

    idleInterval = setInterval(() => {
        idleTimer--;
        updateIdleDisplay();
        if (idleTimer <= 0) logout();
    }, 1000);

    clearIntervalTimer = setInterval(() => {
        clearAll();
        const msg = document.getElementById('panelMessage');
        if (msg) msg.textContent = '🧹 Auto-clear: semua data dihapus (otomatis 10 menit).';
    }, 600000);
}

async function logout() {
    await fetch('/api/auth/logout', { method: 'POST' });
    window.location.href = '/';
}

// ================================================================
//  TAB SWITCH
// ================================================================
function switchTab(tab) {
    document.querySelectorAll('.tab-btn').forEach(el => el.classList.remove('active'));
    document.querySelector(`.tab-btn[data-tab="${tab}"]`).classList.add('active');
    document.getElementById('excelMode').classList.toggle('active', tab === 'excel');
    resetIdleTimer();
}

// ================================================================
//  EXCEL MODE
// ================================================================
function readExcel(file, callback) {
    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const sheet = workbook.Sheets[workbook.SheetNames[0]];
            const json = XLSX.utils.sheet_to_json(sheet, { defval: '' });
            callback(json);
        } catch (err) {
            alert('❌ Gagal membaca file: ' + err.message);
            callback([]);
        }
    };
    reader.readAsArrayBuffer(file);
}

function buildHistoryIndex(rows) {
    historyIndex = {};
    for (const row of rows) {
        const keys = Object.keys(row);
        const to = pick(row, ['TO', 'To', 'to', keys[1] || '']);
        const by = pick(row, ['BY', 'By', 'by', keys[2] || '']);
        const coinRaw = pick(row, ['Coin', 'coin', 'COIN', keys[3] || '']);
        const coin = Number(String(coinRaw).replace(/,/g, '')) || 0;
        const username = String(to).trim().toUpperCase();
        if (!username) continue;
        if (!historyIndex[username]) historyIndex[username] = [];
        historyIndex[username].push({ by: String(by).trim(), coin });
    }
}

function buildTurnoverIndex(rows) {
    turnoverIndex = {};
    for (const row of rows) {
        const keys = Object.keys(row);
        const pemain = pick(row, ['Pemain', 'PLAYER', 'Player', 'player', keys[0] || '']);
        const turnRaw = pick(row, ['TurnOver', 'Turnover', 'TURNOVER', 'turnover', keys[1] || '']);
        const turnover = Number(String(turnRaw).replace(/,/g, '')) || 0;
        const username = String(pemain).trim().toUpperCase();
        if (!username) continue;
        turnoverIndex[username] = turnover;
    }
}

function pick(row, keys) {
    for (const k of keys) {
        if (row[k] !== undefined && row[k] !== null && String(row[k]).trim() !== '') {
            return row[k];
        }
    }
    return '';
}

function fmt(n) { return Number(n || 0).toLocaleString('id-ID'); }

function clean(str) { return String(str || '').trim().toLowerCase(); }

// ================================================================
//  PARSE USERNAME
// ================================================================
function parseUsernamesExcel() {
    const raw = document.getElementById('usernameInputExcel').value;
    usernameList = raw.split('\n').map(x => x.trim()).filter(Boolean);
    document.getElementById('userCountExcel').textContent = usernameList.length + ' user';
    processBonusExcel();
    resetIdleTimer();
}

// ================================================================
//  PROSES BONUS EXCEL (Kirim ke Backend)
// ================================================================
async function processBonusExcel() {
    const percent = parseFloat(document.getElementById('toPercentExcel').value) || 50;

    if (!usernameList.length) {
        document.getElementById('resultBody').innerHTML =
            `<tr><td colspan="7" style="text-align:center;color:#666;padding:40px 0;">Tidak ada username</td></tr>`;
        finalResult = [];
        updateResultCount();
        return;
    }

    // Ambil file dari input
    const historyFile = document.getElementById('historyFile').files[0];
    const transaksiFile = document.getElementById('transaksiFile').files[0];

    if (!historyFile || !transaksiFile) {
        document.getElementById('resultBody').innerHTML =
            `<tr><td colspan="7" style="text-align:center;color:#ff6b6b;padding:40px 0;">⚠️ Upload History dan Transaksi dulu!</td></tr>`;
        return;
    }

    // Kirim ke backend via FormData
    const formData = new FormData();
    formData.append('history', historyFile);
    formData.append('transaksi', transaksiFile);
    formData.append('usernames', JSON.stringify(usernameList));
    formData.append('percent', percent);

    try {
        const r = await fetch('/api/process', {
            method: 'POST',
            body: formData
        });
        const data = await r.json();
        if (!r.ok) throw new Error(data.error || 'Gagal proses');

        finalResult = data.results || [];
        renderResult(finalResult);
        updateResultCount();

    } catch (err) {
        alert('Error: ' + err.message);
        document.getElementById('resultBody').innerHTML =
            `<tr><td colspan="7" style="text-align:center;color:#ff6b6b;padding:40px 0;">❌ ${err.message}</td></tr>`;
    }
}

// ================================================================
//  RENDER RESULT
// ================================================================
function renderResult(results) {
    const tbody = document.getElementById('resultBody');
    if (!results.length) {
        tbody.innerHTML =
            `<tr><td colspan="7" style="text-align:center;color:#51cf66;padding:40px 0;font-weight:700;">🎉 Semua VALID</td></tr>`;
        return;
    }
    let html = '';
    for (let i = 0; i < results.length; i++) {
        const r = results[i];
        html += `<tr>
                            <td>${i+1}</td>
                            <td><strong style="color:#FFD700;">${r.username}</strong></td>
                            <td>${fmt(r.totalCoin)}</td>
                            <td>${fmt(r.turnover)}</td>
                            <td>${fmt(Math.round(r.targetTO))} (${r.percent||50}%)</td>
                            <td class="selisih-negatif">${fmt(Math.round(r.selisih))}</td>
                            <td><span class="status-badge invalid">❌ INVALID</span></td>
                        </tr>`;
    }
    tbody.innerHTML = html;
}

function updateResultCount() {
    const el = document.getElementById('resultCount');
    const count = finalResult.length;
    el.textContent = count + ' invalid';
    el.className = 'badge-count' + (count > 0 ? ' invalid-badge' : '');
}

// ================================================================
//  CLEAR ALL
// ================================================================
function clearAll() {
    usernameList = [];
    historyData = [];
    transaksiData = [];
    historyIndex = {};
    turnoverIndex = {};
    finalResult = [];
    document.getElementById('usernameInputExcel').value = '';
    document.getElementById('resultBody').innerHTML =
        `<tr><td colspan="7" style="text-align:center;color:#666;padding:40px 0;">Data dibersihkan</td></tr>`;
    document.getElementById('userCountExcel').textContent = '0 user';
    document.getElementById('resultCount').textContent = '0 invalid';
    document.getElementById('historyPreview').textContent = '';
    document.getElementById('transaksiPreview').textContent = '';
    document.getElementById('historyFile').value = '';
    document.getElementById('transaksiFile').value = '';
    resetIdleTimer();
}

function clearAllExcel() {
    document.getElementById('usernameInputExcel').value = '';
    usernameList = [];
    document.getElementById('userCountExcel').textContent = '0 user';
    finalResult = [];
    document.getElementById('resultBody').innerHTML =
        `<tr><td colspan="7" style="text-align:center;color:#666;padding:40px 0;">Belum ada data</td></tr>`;
    updateResultCount();
    resetIdleTimer();
}

// ================================================================
//  EVENT LISTENERS
// ================================================================
document.addEventListener('DOMContentLoaded', function() {
    document.getElementById('historyFile').addEventListener('change', function() {
        if (!this.files || !this.files.length) return;
        document.getElementById('historyPreview').textContent = `📊 ${this.files[0].name} siap diupload`;
        resetIdleTimer();
    });

    document.getElementById('transaksiFile').addEventListener('change', function() {
        if (!this.files || !this.files.length) return;
        document.getElementById('transaksiPreview').textContent = `📊 ${this.files[0].name} siap diupload`;
        resetIdleTimer();
    });

    document.getElementById('usernameInputExcel').addEventListener('input', function() {
        clearTimeout(window.parseTimeoutExcel);
        window.parseTimeoutExcel = setTimeout(parseUsernamesExcel, 500);
    });

    document.getElementById('toPercentExcel').addEventListener('input', function() {
        if (this.value > 100) this.value = 100;
        if (this.value < 1) this.value = 1;
    });

    startTimers();
    updateIdleDisplay();
    console.log('🚀 Dashboard v4 — Backend version');
});