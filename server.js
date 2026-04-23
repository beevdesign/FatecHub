const express = require('express');
const sqlite3 = require('sqlite3').verbose();
const bodyParser = require('body-parser');
const cors = require('cors');

const app = express();
app.use(cors());
app.use(bodyParser.json());

const db = new sqlite3.Database('./database.db');

db.run(`
CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    ra TEXT,
    senha TEXT
)
`);

db.run(`INSERT INTO users (ra, senha) VALUES ('12345', '123')`);

app.post('/login', (req, res) => {
    const { ra, senha } = req.body;

    db.get(
        `SELECT * FROM users WHERE ra = ? AND senha = ?`,
        [ra, senha],
        (err, user) => {
            if (user) {
                res.json({ success: true });
            } else {
                res.json({ success: false });
            }
        }
    );
});

app.listen(3000, () => {
    console.log('Servidor rodando em http://localhost:3000');
});
