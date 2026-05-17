/**
 * Recipe Controller — handles the HTTP request/response cycle.
 * Each function delegates work to the service layer and forwards
 * any errors to the global error handler via next(err).
 */
const recipeService = require('../services/recipeService');

/**
 * GET /recipes
 * Accepts an optional ?category= query parameter to filter results.
 */
const getAllRecipes = async (req, res, next) => {
  try {
    const { category } = req.query;
    const recipes = await recipeService.getAllRecipes(category);
    res.json(recipes);
  } catch (err) {
    next(err); // delegate to global error handler in server.js
  }
};

/**
 * GET /recipes/:id
 * Returns a single recipe or a 404 if the ID does not exist.
 */
const getRecipeById = async (req, res, next) => {
  try {
    const recipe = await recipeService.getRecipeById(req.params.id);
    res.json(recipe);
  } catch (err) {
    next(err);
  }
};

/**
 * POST /recipes
 * Creates a new recipe from the request body.
 * Responds with 201 Created and the saved document.
 */
const createRecipe = async (req, res, next) => {
  try {
    const recipe = await recipeService.createRecipe(req.body);
    res.status(201).json(recipe);
  } catch (err) {
    next(err);
  }
};

/**
 * PATCH /recipes/:id
 * Partially updates a recipe — only the fields included in the body are changed.
 */
const updateRecipe = async (req, res, next) => {
  try {
    const recipe = await recipeService.updateRecipe(req.params.id, req.body);
    res.json(recipe);
  } catch (err) {
    next(err);
  }
};

/**
 * DELETE /recipes/:id
 * Removes a recipe and confirms deletion in the response body.
 */
const deleteRecipe = async (req, res, next) => {
  try {
    await recipeService.deleteRecipe(req.params.id);
    res.json({ message: 'Recipe deleted successfully' });
  } catch (err) {
    next(err);
  }
};

module.exports = { getAllRecipes, getRecipeById, createRecipe, updateRecipe, deleteRecipe };
