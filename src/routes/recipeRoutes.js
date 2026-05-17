/**
 * Recipe Routes — maps HTTP verbs and URL patterns to controller functions.
 * This module is mounted at /recipes in server.js, so all paths here are relative.
 */
const express = require('express');
const router = express.Router();
const recipeController = require('../controllers/recipeController');

// GET /recipes         — retrieve all recipes (supports ?category= filter)
router.get('/', recipeController.getAllRecipes);

// POST /recipes        — create a new recipe
router.post('/', recipeController.createRecipe);

// GET /recipes/:id     — retrieve one recipe by ID
router.get('/:id', recipeController.getRecipeById);

// PATCH /recipes/:id   — partially update a recipe
router.patch('/:id', recipeController.updateRecipe);

// DELETE /recipes/:id  — remove a recipe
router.delete('/:id', recipeController.deleteRecipe);

module.exports = router;
