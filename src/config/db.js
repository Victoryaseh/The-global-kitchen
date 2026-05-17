const mongoose = require('mongoose');

/**
 * Connects to MongoDB using the URI from environment variables.
 * Exported as a single module so the connection is reused everywhere (DRY).
 * Exits the process on failure — the API cannot function without the database.
 */
const connectDB = async () => {
  try {
    await mongoose.connect(process.env.MONGODB_URI);
    console.log('MongoDB connected successfully');
  } catch (err) {
    console.error('MongoDB connection failed:', err.message);
    // Exit with a non-zero code so process managers (e.g. PM2) know to restart
    process.exit(1);
  }
};

module.exports = connectDB;
