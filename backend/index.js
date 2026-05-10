require('dotenv').config();
const express    = require('express');
const http       = require('http');
const { Server } = require('socket.io');
const cors       = require('cors');
const { Client } = require('pg');
const { sequelize } = require('./models/index');
const MyFriend      = require('./models/MyFriend');

const app    = express();
const server = http.createServer(app);

// ── Socket.io ────────────────────────────────────────────────
const io = new Server(server, {
  cors: { origin: 'http://localhost:4200', methods: ['GET', 'POST'] },
});

app.use(cors({ origin: 'http://localhost:4200' }));
app.use(express.json());

// ── REST: obtener todos los amigos (carga inicial en Angular) ─
app.get('/friends', async (_req, res) => {
  try {
    const friends = await MyFriend.findAll({ order: [['id', 'ASC']] });
    res.json(friends);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// ── PostgreSQL LISTEN/NOTIFY ──────────────────────────────────
const pgClient = new Client({
  host:     process.env.DB_HOST,
  port:     process.env.DB_PORT,
  database: process.env.DB_NAME,
  user:     process.env.DB_USER,
  password: process.env.DB_PASSWORD,
});

async function startListening() {
  await pgClient.connect();
  await pgClient.query('LISTEN table_changes');
  console.log('Escuchando canal "table_changes" de PostgreSQL...');

  pgClient.on('notification', (msg) => {
    const payload = JSON.parse(msg.payload);
    console.log('Notificación recibida:', payload);

    // Reenviar el evento a todos los clientes Angular conectados
    io.emit('db_change', payload);
  });

  pgClient.on('error', (err) => {
    console.error('Error en cliente pg:', err.message);
  });
}

// ── Arranque ──────────────────────────────────────────────────
const PORT = process.env.PORT || 3000;

server.listen(PORT, async () => {
  try {
    await sequelize.authenticate();
    console.log('Sequelize conectado a PostgreSQL.');
    await startListening();
    console.log(`Servidor corriendo en http://localhost:${PORT}`);
  } catch (err) {
    console.error('Error al iniciar:', err.message);
    process.exit(1);
  }
});
