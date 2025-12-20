const express = require('express');
const cors = require('cors');
const bodyParser = require('body-parser');
const jwt = require('jsonwebtoken');
const db = require('./utils/db');
const ExcelJS = require('exceljs');
const app = express();
const PORT = 3000;
const JWT_SECRET = 'PROINCOR_SECRET_2025'; // ¡Cámbiala en producción!

const corsOptions = {
  origin: 'https://proincorp.com.pe',
  credentials: true,
  optionsSuccessStatus: 200
};

app.use(cors(corsOptions));
app.use(bodyParser.json());
app.use(express.static('public'));

// Middleware de autenticación
const authenticateToken = (req, res, next) => {
  const authHeader = req.headers['authorization'];
  const token = authHeader && authHeader.split(' ')[1];
  if (!token) return res.status(401).json({ error: 'Token requerido' });

  jwt.verify(token, JWT_SECRET, (err, user) => {
    if (err) return res.status(403).json({ error: 'Token inválido' });
    req.user = user;
    next();
  });
};

// Login: sin auth
app.post('/api/login', async (req, res) => {
  const { user, pass } = req.body;
  try {
    const result = await db.query(
      'SELECT Id_User, User_Name, User_Tipe FROM Users WHERE User_Name = $1 AND User_Psw = $2',
      [user, pass]
    );
    if (result.rows.length > 0) {
      const userData = result.rows[0];
      const token = jwt.sign(
        { id: userData.id_user, username: userData.user_name, type: userData.user_tipe },
        JWT_SECRET,
        { expiresIn: '24h' }
      );
      res.json({ success: true, user: userData, token });
    } else {
      res.json({ success: false, message: 'Usuario o contraseña incorrectos' });
    }
  } catch (err) {
    console.error(err);
    res.status(500).json({ success: false, message: 'Error en la base de datos' });
  }
});

// Rutas protegidas
app.post('/api/register', authenticateToken, async (req, res) => {
  const { Veh_Id, Veh_Tipe, Veh_Vel, Veh_Dir, Veh_Date, Veh_Hour } = req.body;
  try {
    const result = await db.query(
      `INSERT INTO Registers (Veh_Id, Veh_Tipe, Veh_Vel, Veh_Dir, Veh_Date, Veh_Hour)
       VALUES ($1, $2, $3, $4, $5, $6) RETURNING Id_Register`,
      [Veh_Id, Veh_Tipe, Veh_Vel, Veh_Dir, Veh_Date, Veh_Hour]
    );
    res.json({ success: true, id: result.rows[0].id_register });
  } catch (err) {
    console.error(err);
    res.status(500).json({ success: false, message: 'Error al registrar' });
  }
});

app.get('/api/registers', authenticateToken, async (req, res) => {
  const { start, end } = req.query;
  if (!start || !end) return res.status(400).json({ error: 'Fechas requeridas' });

  const startDate = new Date(start);
  const endDate = new Date(end);
  const diffDays = Math.ceil((endDate - startDate) / (1000 * 60 * 60 * 24));
  if (diffDays > 10) return res.status(400).json({ error: 'Rango máximo: 10 días' });

  try {
    const result = await db.query(
      `SELECT * FROM Registers 
       WHERE Veh_Date BETWEEN $1 AND $2 
       ORDER BY Reg_Date DESC`,
      [start, end]
    );
    res.json(result.rows);
  } catch (err) {
    res.status(500).json({ error: 'Error al consultar' });
  }
});

app.put('/api/register/:id', authenticateToken, async (req, res) => {
  const { id } = req.params;
  const { Veh_Id, Veh_Tipe, Veh_Vel, Veh_Dir, Veh_Date, Veh_Hour } = req.body;
  try {
    await db.query(
      `UPDATE Registers 
       SET Veh_Id = $1, Veh_Tipe = $2, Veh_Vel = $3, Veh_Dir = $4, Veh_Date = $5, Veh_Hour = $6
       WHERE Id_Register = $7`,
      [Veh_Id, Veh_Tipe, Veh_Vel, Veh_Dir, Veh_Date, Veh_Hour, id]
    );
    res.json({ success: true });
  } catch (err) {
    res.status(500).json({ success: false });
  }
});

app.get('/api/download-excel', authenticateToken, async (req, res) => {
  const { start, end } = req.query;
  if (!start || !end) return res.status(400).send('Fechas requeridas');

  const startDate = new Date(start);
  const endDate = new Date(end);
  const diffDays = Math.ceil((endDate - startDate) / (1000 * 60 * 60 * 24));
  if (diffDays > 10) return res.status(400).send('Máximo 10 días');

  try {
    const result = await db.query(
      `SELECT * FROM Registers 
       WHERE Veh_Date BETWEEN $1 AND $2`,
      [start, end]
    );

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Registros');

    worksheet.columns = [
      { header: 'ID', key: 'id_register', width: 10 },
      { header: 'PLACA', key: 'veh_id', width: 15 },
      { header: 'TIPO', key: 'veh_tipe', width: 20 },
      { header: 'VELOCIDAD (KM/H)', key: 'veh_vel', width: 10 },
      { header: 'SENTIDO', key: 'veh_dir', width: 15 },
      { header: 'FECHA', key: 'veh_date', width: 15 },
      { header: 'HORA', key: 'veh_hour', width: 15 },
      { header: 'REGISTRADO', key: 'reg_date', width: 20 }
    ];

    result.rows.forEach(row => {
      worksheet.addRow({
        id_register: row.id_register,
        veh_id: row.veh_id,
        veh_tipe: row.veh_tipe,
        veh_vel: row.veh_vel,
        veh_dir: row.veh_dir,
        veh_date: row.veh_date.toISOString().split('T')[0],
        veh_hour: row.veh_hour,
        reg_date: new Date(row.reg_date).toLocaleString()
      });
    });

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="registros_proincor.xlsx"');

    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    console.error(err);
    res.status(500).send('Error al generar Excel');
  }
});

app.post('/api/users', authenticateToken, async (req, res) => {
  // Solo admin puede crear usuarios
  if (req.user.type !== 'admin') {
    return res.status(403).json({ success: false, message: 'Acceso denegado' });
  }
  const { User_Name, User_Psw, User_Tipe } = req.body;
  try {
    const tokenValue = require('crypto').randomBytes(32).toString('hex');
    await db.query(
      `INSERT INTO Users (User_Name, User_Psw, User_Tipe, User_Token, User_Token_Date)
       VALUES ($1, $2, $3, $4, NOW())`,
      [User_Name, User_Psw, User_Tipe, tokenValue]
    );
    res.json({ success: true });
  } catch (err) {
    res.status(500).json({ success: false });
  }
});

app.listen(PORT, () => {
  console.log(`✅ Servidor corriendo en http://localhost:${PORT}`);
});
