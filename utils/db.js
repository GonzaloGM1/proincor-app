const { Pool } = require('pg');

const pool = new Pool({
  user: 'proincor_usuario_bd',
  host: 'localhost',
  database: 'proincor_CV_Vehicular',
  password: '@ntenas2016',
  port: 5432,
});

module.exports = {
  query: (text, params) => pool.query(text, params),
};