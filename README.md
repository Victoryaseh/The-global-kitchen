# The Global Kitchen API

A RESTful API for managing a digital cookbook, built with Node.js, Express, and MongoDB.

## Tech Stack

- **Runtime:** Node.js
- **Framework:** Express v5
- **Database:** MongoDB with Mongoose ODM
- **Configuration:** dotenv

## Features

- Create, read, update, and delete recipes
- Filter recipes by category
- Schema validation with Mongoose (required fields, enums, min values)
- Indexed category field for fast lookups
- Global error handling with proper HTTP status codes
- 3-Tier layered architecture (Routes → Controllers → Services → Models)

## Installation & Setup

1. Clone the repository:
   ```bash
   git clone [your-repo-url]
   ```

2. Install dependencies:
   ```bash
   npm install
   ```

3. Create a `.env` file in the root directory and add:
   ```
   PORT=3000
   MONGODB_URI=mongodb://localhost:27017/globalKitchen
   ```

4. Start the server:
   ```bash
   npm start
   ```

## API Endpoints

| Method | Endpoint          | Description                        |
|--------|-------------------|------------------------------------|
| GET    | /recipes          | Get all recipes (filter by category with `?category=`) |
| POST   | /recipes          | Create a new recipe                |
| GET    | /recipes/:id      | Get a single recipe by ID          |
| PATCH  | /recipes/:id      | Update specific fields of a recipe |
| DELETE | /recipes/:id      | Delete a recipe                    |

## Recipe Schema

```json
{
  "title": "Jollof Rice",
  "ingredients": ["rice", "tomatoes", "onion", "pepper"],
  "instructions": "Cook the tomato base, add rice and stock, simmer until done.",
  "cookingTime": 45,
  "difficulty": "Medium",
  "category": "West African"
}
```

- `difficulty` must be one of: `Easy`, `Medium`, `Hard`
- `cookingTime` must be a positive number (in minutes)
