// Load environment variables first — must run before any module that reads process.env
require('dotenv').config();

const express = require('express');
const connectDB = require('./src/config/db');
const recipeRoutes = require('./src/routes/recipeRoutes');

const app = express();
const PORT = process.env.PORT || 3000;

// Establish MongoDB connection before the server starts accepting requests
connectDB();

// Parse incoming JSON request bodies
app.use(express.json());

// Mount recipe routes — all recipe endpoints live under /recipes
app.use('/recipes', recipeRoutes);

// Global error handler — Express identifies this by its four-parameter signature (err, req, res, next).
// Any call to next(err) from a controller lands here, keeping error logic in one place.
app.use((err, req, res, next) => {
  const status = err.status || 500;
  res.status(status).json({ error: err.message || 'Internal Server Error' });
});

app.listen(PORT, () => {
  console.log(`Server running on port ${PORT}`);
});
