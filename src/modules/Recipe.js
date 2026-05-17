const mongoose = require('mongoose');

/**
 * Mongoose schema for a Recipe document.
 * Schema-level validation runs before any data reaches the database,
 * ensuring data hygiene regardless of which service calls the model.
 */
const recipeSchema = new mongoose.Schema(
  {
    title: {
      type: String,
      required: [true, 'Title is required'],
      trim: true, // strips leading/trailing whitespace automatically
    },
    ingredients: {
      type: [String], // stored as an array of strings in BSON
      required: [true, 'Ingredients are required'],
    },
    instructions: {
      type: String,
      required: [true, 'Instructions are required'],
      trim: true,
    },
    cookingTime: {
      type: Number, // explicit Number BSON type — never stored as a string
      required: [true, 'Cooking time is required'],
      min: [1, 'Cooking time must be at least 1 minute'],
    },
    difficulty: {
      type: String,
      required: [true, 'Difficulty is required'],
      // Restricts accepted values to a fixed set, preventing arbitrary strings
      enum: {
        values: ['Easy', 'Medium', 'Hard'],
        message: 'Difficulty must be Easy, Medium, or Hard',
      },
    },
    category: {
      type: String,
      required: [true, 'Category is required'],
      trim: true,
    },
  },
  {
    // Automatically adds createdAt and updatedAt fields using real BSON Date types
    timestamps: true,
  }
);

// Index on category because GET /recipes filters heavily on this field.
// Without the index, MongoDB scans the entire collection for every filtered request.
recipeSchema.index({ category: 1 });

module.exports = mongoose.model('Recipe', recipeSchema);
