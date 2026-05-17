/**
 * Recipe Service — contains all business logic for recipe operations.
 * Controllers stay thin; validation and data rules live here.
 */
const Recipe = require('../modules/Recipe');

/**
 * Returns all recipes. If a category string is provided,
 * the query uses the indexed category field to filter results efficiently.
 */
const getAllRecipes = async (category) => {
  const filter = category ? { category } : {};
  return Recipe.find(filter);
};

/**
 * Fetches a single recipe by its MongoDB ObjectId.
 * Throws a 404 error instead of returning null so the controller
 * doesn't need to repeat the "not found" check.
 */
const getRecipeById = async (id) => {
  const recipe = await Recipe.findById(id);
  if (!recipe) {
    const err = new Error('Recipe not found');
    err.status = 404;
    throw err;
  }
  return recipe;
};

/**
 * Creates a new recipe after validating business rules.
 * cookingTime is checked here (service layer) in addition to schema-level min,
 * so we can return a meaningful 400 before Mongoose even runs its validators.
 */
const createRecipe = async (data) => {
  if (data.cookingTime !== undefined && data.cookingTime <= 0) {
    const err = new Error('Cooking time must be a positive number');
    err.status = 400;
    throw err;
  }
  return Recipe.create(data);
};

/**
 * Partially updates a recipe (PATCH semantics — only supplied fields change).
 * `new: true`       — returns the updated document rather than the original.
 * `runValidators: true` — Mongoose skips schema validators on update by default;
 *                         this flag re-enables them so constraints still apply.
 */
const updateRecipe = async (id, data) => {
  if (data.cookingTime !== undefined && data.cookingTime <= 0) {
    const err = new Error('Cooking time must be a positive number');
    err.status = 400;
    throw err;
  }
  const recipe = await Recipe.findByIdAndUpdate(id, data, {
    new: true,
    runValidators: true,
  });
  if (!recipe) {
    const err = new Error('Recipe not found');
    err.status = 404;
    throw err;
  }
  return recipe;
};

/**
 * Removes a recipe by ID.
 * Throws 404 if the ID doesn't match any document,
 * so the controller can respond with the correct status.
 */
const deleteRecipe = async (id) => {
  const recipe = await Recipe.findByIdAndDelete(id);
  if (!recipe) {
    const err = new Error('Recipe not found');
    err.status = 404;
    throw err;
  }
  return recipe;
};

module.exports = { getAllRecipes, getRecipeById, createRecipe, updateRecipe, deleteRecipe };
