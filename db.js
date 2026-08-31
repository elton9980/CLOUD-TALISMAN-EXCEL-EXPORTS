const { Pool } = require('pg');
require('dotenv').config();

// Local Pool for Authentication and User Data
const localPool = new Pool({
  user: process.env.LOCAL_DB_USER,
  host: process.env.LOCAL_DB_HOST,
  database: process.env.LOCAL_DB_NAME,
  password: process.env.LOCAL_DB_PASSWORD,
  port: process.env.LOCAL_DB_PORT,
});

// Remote Pool for SQL Queries (pmssrvd and pmssivd)
const remotePool = new Pool({
  user: process.env.REMOTE_DB_USER,
  host: process.env.REMOTE_DB_HOST,
  database: process.env.REMOTE_DB_NAME,
  password: process.env.REMOTE_DB_PASSWORD,
  port: process.env.REMOTE_DB_PORT,
});

module.exports = {
  localPool,
  remotePool,
};