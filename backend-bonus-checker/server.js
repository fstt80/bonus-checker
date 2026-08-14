const express = require('express');
const session = require('express-session');
const cors = require('cors');
const multer = require('multer');
const xlsx = require('xlsx');
const path = require('path');
const fs = require('fs');

const app = express();
const PORT = process.env.PORT || 3000;

// ======================== KONFIGURASI ========================
// Password hashed pake SHA-256 (dari password: 6HMQn7J4t19K18Colxtoto)
// Hash: cb8864d2d2030712a331dc40017f0cc4de0928718ea095f53c42d
const HASHED_PASSWORD = "cb8864d2d2030712a331dc40017f0cc4de0928718ea095f53c42d";

// Middleware
app.use(cors({
    origin: '*',
    credentials: true
}));
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(express.static('public'));

// Session dengan HttpOnly cookie
app.use(session({
    secret: 'rahasia-bonus-checker-12345',
    resave: false,
    saveUninitialized: false,
    cookie: {
        httpOnly: true,
        secure: false, // set true kalau pake HTTPS (Render udah HTTPS)
        maxAge: 600000 // 10 menit
    }
}));

// ======================== MIDDLEWARE ========================
function isAuthenticated(req, res, next) {
    if (req.session && req.session.isLoggedIn) {
        return next();
    }
    res.status(401).json({ error: 'Unauthorized' });
}

// ======================== ROUTES ========================

// 1. Login
app.post('/api/auth/login', async (req, res) => {
    const { username, password } = req.body;

    if (!username || !password) {
        return res.status(400).json({ error: 'Isi ID dan password.' });
    }

    // Hash password input
    const crypto = require('crypto');
    const hash = crypto.createHash('sha256').update(password).digest('hex');

    if (username === 'admin' && hash === HASHED_PASSWORD) {
        req.session.isLoggedIn = true;
        req.session.loginTime = Date.now();
        return res.json({ success: true, message: 'Login berhasil' });
    } else {
        return res.status(401).json({ error: 'ID atau password salah.' });
    }
});

// 2. Check session
app.get('/api/auth/status', (req, res) => {
    if (req.session && req.session.isLoggedIn) {
        return res.json({ loggedIn: true });
    }
    return res.json({ loggedIn: false });
});

// 3. Logout
app.post('/api/auth/logout', (req, res) => {
    req.session.destroy();
    res.json({ success: true });
});

// 4. Serve dashboard (hanya jika login)
app.get('/dashboard', (req, res) => {
    if (req.session && req.session.isLoggedIn) {
        res.sendFile(path.join(__dirname, 'public', 'dashboard.html'));
    } else {
        res.redirect('/');
    }
});

// 5. Upload & Proses Excel
const upload = multer({ dest: 'uploads/' });

app.post('/api/process', isAuthenticated, upload.fields([
    { name: 'history', maxCount: 1 },
    { name: 'transaksi', maxCount: 1 }
]), (req, res) => {
    try {
        const files = req.files;
        let historyData = [];
        let transaksiData = [];
        let historyIndex = {};
        let turnoverIndex = {};

        // Baca file history
        if (files.history) {
            const wb = xlsx.readFile(files.history[0].path);
            const sheet = wb.Sheets[wb.SheetNames[0]];
            historyData = xlsx.utils.sheet_to_json(sheet, { defval: '' });
            fs.unlinkSync(files.history[0].path);
        }

        // Baca file transaksi
        if (files.transaksi) {
            const wb = xlsx.readFile(files.transaksi[0].path);
            const sheet = wb.Sheets[wb.SheetNames[0]];
            transaksiData = xlsx.utils.sheet_to_json(sheet, { defval: '' });
            fs.unlinkSync(files.transaksi[0].path);
        }

        // Build index history
        for (const row of historyData) {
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

        // Build turnover index
        for (const row of transaksiData) {
            const keys = Object.keys(row);
            const pemain = pick(row, ['Pemain', 'PLAYER', 'Player', 'player', keys[0] || '']);
            const turnRaw = pick(row, ['TurnOver', 'Turnover', 'TURNOVER', 'turnover', keys[1] || '']);
            const turnover = Number(String(turnRaw).replace(/,/g, '')) || 0;
            const username = String(pemain).trim().toUpperCase();
            if (!username) continue;
            turnoverIndex[username] = turnover;
        }

        // Proses bonus
        const usernameList = req.body.usernames ? JSON.parse(req.body.usernames) : [];
        const percent = parseFloat(req.body.percent) || 50;
        const results = [];

        for (const username of usernameList) {
            const u = username.toUpperCase();
            const history = historyIndex[u];
            if (!history) continue;

            let bonusIndex = -1;
            for (let i = 0; i < history.length; i++) {
                if (String(history[i].by).toLowerCase().trim() === 'wikaabotbonus1') {
                    bonusIndex = i;
                    break;
                }
            }
            if (bonusIndex === -1) continue;

            const rowsToSum = [history[bonusIndex]];
            if (bonusIndex + 1 < history.length) {
                rowsToSum.push(history[bonusIndex + 1]);
            }

            let totalCoin = 0;
            for (const row of rowsToSum) {
                totalCoin += Number(row.coin) || 0;
            }

            const turnover = Number(turnoverIndex[u]) || 0;
            const targetTO = totalCoin * (percent / 100);
            const selisih = turnover - targetTO;
            const invalid = selisih < 0;

            if (invalid) {
                results.push({
                    username: u,
                    totalCoin,
                    turnover,
                    targetTO,
                    percent,
                    selisih
                });
            }
        }

        res.json({ success: true, results });

    } catch (err) {
        console.error(err);
        res.status(500).json({ error: err.message });
    }
});

// ======================== HELPERS ========================
function pick(row, keys) {
    for (const k of keys) {
        if (row[k] !== undefined && row[k] !== null && String(row[k]).trim() !== '') {
            return row[k];
        }
    }
    return '';
}

// ======================== SERVE INDEX ========================
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, 'index.html'));
});

// ======================== RUN ========================
app.listen(PORT, '0.0.0.0', () => {
    console.log(`🚀 Server jalan di http://localhost:${PORT}`);
});