// Seed script — populates the local MongoDB with sample recipes
// Run with: node seed.js
require('dotenv').config();
const mongoose = require('mongoose');
const Recipe = require('./src/modules/Recipe');

const sampleRecipes = [
  {
    title: 'Jollof Rice',
    ingredients: ['rice', 'tomatoes', 'onion', 'scotch bonnet', 'chicken stock'],
    instructions:
      'Blend tomatoes and pepper. Fry the paste in oil, add stock, bring to a boil, then add washed rice. Cover and cook on low heat until done.',
    cookingTime: 60,
    difficulty: 'Medium',
    category: 'West African',
  },
  {
    title: 'Spaghetti Carbonara',
    ingredients: ['spaghetti', 'eggs', 'pancetta', 'parmesan', 'black pepper'],
    instructions:
      'Cook pasta al dente. Fry pancetta until crispy. Mix eggs and cheese off heat. Combine everything quickly.',
    cookingTime: 30,
    difficulty: 'Easy',
    category: 'Italian',
  },
  {
    title: 'Egusi Soup',
    ingredients: ['egusi', 'palm oil', 'spinach', 'stockfish', 'crayfish', 'onion'],
    instructions:
      'Fry egusi in palm oil until fragrant. Add stock and protein. Simmer for 20 minutes. Add vegetables last.',
    cookingTime: 90,
    difficulty: 'Hard',
    category: 'West African',
  },
  {
    title: 'Chicken Tikka Masala',
    ingredients: ['chicken', 'yoghurt', 'tomatoes', 'cream', 'garam masala', 'garlic', 'ginger'],
    instructions:
      'Marinate chicken in yoghurt and spices. Grill, then simmer in a creamy tomato sauce.',
    cookingTime: 50,
    difficulty: 'Medium',
    category: 'Indian',
  },
  {
    title: 'Beef Tacos',
    ingredients: ['tortillas', 'minced beef', 'taco seasoning', 'cheddar', 'salsa', 'sour cream'],
    instructions:
      'Brown the beef with taco seasoning. Warm tortillas. Assemble with toppings.',
    cookingTime: 20,
    difficulty: 'Easy',
    category: 'Mexican',
  },
];

const seed = async () => {
  await mongoose.connect(process.env.MONGODB_URI);
  console.log('Connected to MongoDB');

  // Clear existing data so re-running this script starts fresh
  await Recipe.deleteMany({});
  console.log('Cleared existing recipes');

  const inserted = await Recipe.insertMany(sampleRecipes);
  console.log(`Inserted ${inserted.length} recipes:`);
  inserted.forEach((r) => console.log(`  - [${r._id}] ${r.title} (${r.category})`));

  await mongoose.disconnect();
  console.log('Done. Open MongoDB Compass and connect to mongodb://localhost:27017/globalKitchen to view your data.');
};

seed().catch((err) => {
  console.error(err);
  process.exit(1);
});
