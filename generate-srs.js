// Generates "the global kitchen SRS.docx" in the project root.
// Run with: node generate-srs.js
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel,
  Table, TableRow, TableCell, WidthType, BorderStyle,
  AlignmentType, ShadingType, PageBreak, Header,
  NumberFormat, convertInchesToTwip
} = require('docx');
const fs = require('fs');

// ─── Helpers ──────────────────────────────────────────────────────────────────

const BRAND   = '2E74B5'; // Word-style dark blue
const SHADE   = 'D6E4F0'; // light blue for table headers
const CODE_BG = 'F2F2F2'; // light grey for code blocks
const BLACK   = '000000';
const WHITE   = 'FFFFFF';

const h1 = (text) => new Paragraph({
  text,
  heading: HeadingLevel.HEADING_1,
  spacing: { before: 400, after: 200 },
  border: { bottom: { color: BRAND, size: 6, style: BorderStyle.SINGLE } },
});

const h2 = (text) => new Paragraph({
  text,
  heading: HeadingLevel.HEADING_2,
  spacing: { before: 300, after: 150 },
});

const h3 = (text) => new Paragraph({
  text,
  heading: HeadingLevel.HEADING_3,
  spacing: { before: 200, after: 100 },
});

const p = (text, options = {}) => new Paragraph({
  children: [new TextRun({ text, size: 22, color: BLACK, ...options })],
  spacing: { after: 120 },
});

const bold = (text) => new Paragraph({
  children: [new TextRun({ text, bold: true, size: 22, color: BLACK })],
  spacing: { after: 100 },
});

const bullet = (text, level = 0) => new Paragraph({
  children: [new TextRun({ text, size: 22, color: BLACK })],
  bullet: { level },
  spacing: { after: 80 },
});

const code = (text) => new Paragraph({
  children: [new TextRun({
    text,
    font: 'Courier New',
    size: 18,
    color: '1F497D',
  })],
  shading: { type: ShadingType.CLEAR, fill: CODE_BG },
  spacing: { after: 40 },
  indent: { left: convertInchesToTwip(0.3) },
});

const spacer = () => new Paragraph({ text: '', spacing: { after: 100 } });

// Header cell (blue background, white bold text)
const thCell = (text, width = 20) => new TableCell({
  children: [new Paragraph({
    children: [new TextRun({ text, bold: true, color: WHITE, size: 20 })],
    alignment: AlignmentType.CENTER,
  })],
  shading: { type: ShadingType.CLEAR, fill: BRAND },
  width: { size: width, type: WidthType.PERCENTAGE },
});

// Data cell
const tdCell = (text, width = 20, shade = false) => new TableCell({
  children: [new Paragraph({
    children: [new TextRun({ text, size: 20, color: BLACK })],
  })],
  shading: shade ? { type: ShadingType.CLEAR, fill: SHADE } : undefined,
  width: { size: width, type: WidthType.PERCENTAGE },
});

const codeCell = (text) => new TableCell({
  children: [new Paragraph({
    children: [new TextRun({ text, font: 'Courier New', size: 18, color: '1F497D' })],
    shading: { type: ShadingType.CLEAR, fill: CODE_BG },
  })],
  width: { size: 40, type: WidthType.PERCENTAGE },
});

// ─── Document sections ────────────────────────────────────────────────────────

const titlePage = [
  spacer(), spacer(), spacer(),
  new Paragraph({
    children: [new TextRun({ text: 'Software Requirements Specification', bold: true, size: 56, color: BRAND })],
    alignment: AlignmentType.CENTER,
    spacing: { after: 200 },
  }),
  new Paragraph({
    children: [new TextRun({ text: 'The Global Kitchen — Recipe API', bold: true, size: 40, color: '404040' })],
    alignment: AlignmentType.CENTER,
    spacing: { after: 400 },
  }),
  new Paragraph({
    children: [new TextRun({ text: 'Version 1.1  |  Date: 2026-05-17  |  Status: Final', size: 22, color: '666666' })],
    alignment: AlignmentType.CENTER,
    spacing: { after: 120 },
  }),
  new Paragraph({
    children: [new TextRun({ text: 'Author: Victory Aseh', size: 22, color: '666666' })],
    alignment: AlignmentType.CENTER,
    spacing: { after: 120 },
  }),
  new Paragraph({ children: [new PageBreak()] }),
];

// ─── Section 1 ────────────────────────────────────────────────────────────────
const section1 = [
  h1('1. Introduction'),
  h2('1.1 Purpose'),
  p('This document specifies the software requirements for The Global Kitchen, a backend RESTful API that manages a digital recipe cookbook. It serves as a reference for development, testing, and evaluation of the system.'),
  h2('1.2 Scope'),
  p('The Global Kitchen API provides full CRUD (Create, Read, Update, Delete) operations on recipe data stored in a local MongoDB database. It is a server-side application with no frontend; all interaction occurs through HTTP requests to defined API endpoints.'),
  h2('1.3 Definitions and Abbreviations'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Term', 25), thCell('Definition', 75)] }),
      ...[
        ['API',     'Application Programming Interface'],
        ['REST',    'Representational State Transfer'],
        ['CRUD',    'Create, Read, Update, Delete'],
        ['BSON',    "Binary JSON — MongoDB's native data format"],
        ['ODM',     'Object Document Mapper (Mongoose)'],
        ['SRS',     'Software Requirements Specification'],
        ['HTTP',    'Hypertext Transfer Protocol'],
        ['JSON',    'JavaScript Object Notation'],
        ['URI',     'Uniform Resource Identifier'],
        ['.env',    'File storing environment-specific configuration variables'],
      ].map(([t, d], i) => new TableRow({
        children: [tdCell(t, 25, i % 2 === 0), tdCell(d, 75, i % 2 === 0)],
      })),
    ],
  }),
  spacer(),
  h2('1.4 References'),
  bullet('Node.js Documentation — nodejs.org/en/docs'),
  bullet('Express.js Documentation — expressjs.com'),
  bullet('Mongoose Documentation — mongoosejs.com/docs'),
  bullet('MongoDB Documentation — mongodb.com/docs'),
];

// ─── Section 2 ────────────────────────────────────────────────────────────────
const section2 = [
  spacer(),
  h1('2. Overall Description'),
  h2('2.1 Product Perspective'),
  p('The Global Kitchen is a standalone backend service. It exposes a JSON-based REST API that any HTTP client (Postman, a browser, or a frontend application) can consume. It connects to a local MongoDB database instance to persist recipe data.'),
  h2('2.2 Product Functions'),
  p('At a high level, the system must:'),
  bullet('Store recipe documents in a MongoDB collection'),
  bullet('Allow clients to retrieve all recipes, optionally filtered by cuisine category'),
  bullet('Allow clients to retrieve a single recipe by its unique ID'),
  bullet('Allow clients to submit new recipes'),
  bullet('Allow clients to update specific fields of an existing recipe'),
  bullet('Allow clients to delete a recipe'),
  bullet('Validate all incoming data before writing to the database'),
  bullet('Return meaningful HTTP status codes and error messages for invalid requests'),
  h2('2.3 User Classes'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('User Class', 30), thCell('Description', 70)] }),
      new TableRow({ children: [tdCell('API Client', 30), tdCell('Any HTTP client (Postman, web frontend, mobile app) that consumes the endpoints', 70)] }),
      new TableRow({ children: [tdCell('Developer', 30, true), tdCell('The engineer who builds, maintains, and extends the API', 70, true)] }),
    ],
  }),
  spacer(),
  h2('2.4 Operating Environment'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Component', 30), thCell('Detail', 70)] }),
      ...([
        ['Runtime',   'Node.js v18 or higher'],
        ['Framework', 'Express.js v5'],
        ['Database',  'MongoDB (local instance on port 27017)'],
        ['ODM',       'Mongoose v9'],
        ['Platform',  'Windows / macOS / Linux'],
      ]).map(([c, d], i) => new TableRow({
        children: [tdCell(c, 30, i % 2 === 0), tdCell(d, 70, i % 2 === 0)],
      })),
    ],
  }),
];

// ─── Section 3 ────────────────────────────────────────────────────────────────
const section3 = [
  spacer(),
  h1('3. System Architecture'),
  p('The application follows a 3-Tier Layered Architecture that separates concerns across four distinct layers:'),
  spacer(),
  code('HTTP Request'),
  code('     │'),
  code('     ▼'),
  code('┌─────────────┐'),
  code('│   Routes    │  Maps URL patterns to controllers'),
  code('└──────┬──────┘'),
  code('       │'),
  code('       ▼'),
  code('┌─────────────┐'),
  code('│ Controllers │  Handles req/res cycle'),
  code('└──────┬──────┘'),
  code('       │'),
  code('       ▼'),
  code('┌─────────────┐'),
  code('│  Services   │  Business logic & validation'),
  code('└──────┬──────┘'),
  code('       │'),
  code('       ▼'),
  code('┌─────────────┐'),
  code('│   Models    │  BSON schema & DB queries'),
  code('└──────┬──────┘'),
  code('       │'),
  code('       ▼'),
  code('  MongoDB (localhost:27017/globalKitchen)'),
  spacer(),
  h2('3.1 Layer Responsibilities'),
  h3('Routes — src/routes/recipeRoutes.js'),
  p('Registers HTTP verb + path combinations and connects them to the appropriate controller function. Contains no logic.'),
  h3('Controllers — src/controllers/recipeController.js'),
  p('Extracts data from the HTTP request (params, query, body), calls the correct service function, and sends the HTTP response. Errors are delegated to the global handler via next(err).'),
  h3('Services — src/services/recipeService.js'),
  p('Enforces business rules (e.g., cooking time must be positive). Interacts with the Model to perform database operations. Throws typed errors with HTTP status codes attached.'),
  h3('Models — src/modules/Recipe.js'),
  p('Defines the Mongoose schema with BSON type declarations, validation constraints, and database indexes.'),
  h3('Config — src/config/db.js'),
  p('Exports a single connectDB function. Centralising the connection ensures it is initialised once and reused throughout the application (DRY principle).'),
  h2('3.2 Project File Structure'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('File / Folder', 50), thCell('Purpose', 50)] }),
      ...([
        ['server.js',                         'Application entry point; mounts routes and global error handler'],
        ['seed.js',                           'Standalone script to populate MongoDB with sample recipe data'],
        ['queries.mongodb',                   'Raw MongoDB queries for MongoDB Compass Playground or mongosh'],
        ['.env',                              'Environment variables (PORT, MONGODB_URI) — not committed to git'],
        ['.gitignore',                        'Excludes node_modules/ and .env from version control'],
        ['src/config/db.js',                  'Single MongoDB connection module'],
        ['src/modules/Recipe.js',             'Mongoose schema and model definition'],
        ['src/services/recipeService.js',     'All business logic and data access functions'],
        ['src/controllers/recipeController.js', 'HTTP request/response handlers'],
        ['src/routes/recipeRoutes.js',        'Express router with all endpoint definitions'],
      ]).map(([f, d], i) => new TableRow({
        children: [codeCell(f), tdCell(d, 50, i % 2 === 0)],
      })),
    ],
  }),
];

// ─── Section 4 ────────────────────────────────────────────────────────────────
const section4 = [
  spacer(),
  h1('4. Functional Requirements'),
  h2('4.1 Recipe Data Fields'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Field', 25), thCell('Type', 25), thCell('Constraints', 50)] }),
      ...([
        ['title',        'String',           'Required, trimmed'],
        ['ingredients',  'Array of Strings', 'Required'],
        ['instructions', 'String',           'Required, trimmed'],
        ['cookingTime',  'Number (minutes)', 'Required, minimum value: 1'],
        ['difficulty',   'String (enum)',    'Required; must be Easy, Medium, or Hard'],
        ['category',     'String',           'Required, trimmed; indexed for fast lookups'],
        ['createdAt',    'Date',             'Auto-generated by Mongoose timestamps'],
        ['updatedAt',    'Date',             'Auto-generated by Mongoose timestamps'],
      ]).map(([f, t, c], i) => new TableRow({
        children: [codeCell(f), tdCell(t, 25, i % 2 === 0), tdCell(c, 50, i % 2 === 0)],
      })),
    ],
  }),
  spacer(),
  h2('4.2 CRUD Operations'),
  h3('FR-01: Retrieve All Recipes — GET /recipes'),
  bullet('Returns an array of all recipe documents in the database.'),
  bullet('If a category query parameter is provided (e.g., ?category=Italian), only recipes matching that category are returned.'),
  bullet('Response: 200 OK with a JSON array.'),
  h3('FR-02: Retrieve a Single Recipe — GET /recipes/:id'),
  bullet('Returns the recipe document matching the given MongoDB ObjectId.'),
  bullet('If no document matches, returns 404 Not Found.'),
  bullet('Response: 200 OK with a JSON object.'),
  h3('FR-03: Create a Recipe — POST /recipes'),
  bullet('Validates the request body, then inserts a new recipe document.'),
  bullet('All required fields must be present; cookingTime must be positive; difficulty must be an allowed enum value.'),
  bullet('Response: 201 Created with the saved document (including _id and timestamps).'),
  h3('FR-04: Update a Recipe — PATCH /recipes/:id'),
  bullet('Updates only the fields supplied in the request body; all other fields remain unchanged.'),
  bullet('Schema validators run on updated fields. cookingTime, if provided, must be positive.'),
  bullet('Response: 200 OK with the updated document, or 404 if the ID does not exist.'),
  h3('FR-05: Delete a Recipe — DELETE /recipes/:id'),
  bullet('Permanently removes the recipe from the database.'),
  bullet('Response: 200 OK with a confirmation message, or 404 if the ID does not exist.'),
  h2('4.3 Data Validation'),
  p('Validation is enforced at two levels:'),
  bullet('Service Layer — Business rules in recipeService.js are checked before the database is touched (e.g., cookingTime > 0). Returns a 400 Bad Request with a descriptive message.', 0),
  bullet('Schema Layer — Mongoose constraints (required, min, enum, trim) act as a final safety net before data is written to MongoDB.', 0),
  h2('4.4 Database Seeding'),
  p('A standalone seed.js script is provided to populate the local MongoDB with five sample recipes covering multiple categories (West African, Italian, Indian, Mexican). Run it with:'),
  code('node seed.js'),
  p('The script clears existing data before inserting, so it can be re-run safely to reset the database to a known state.'),
  h2('4.5 Raw Query Reference'),
  p('A queries.mongodb file is included containing all CRUD operations written in MongoDB shell syntax. This file can be opened and executed directly in MongoDB Compass (Playground tab) or with the mongosh shell, and serves as a reference for the raw database interactions that the API performs internally.'),
];

// ─── Section 5 ────────────────────────────────────────────────────────────────
const section5 = [
  spacer(),
  h1('5. Non-Functional Requirements'),
  h2('5.1 Performance'),
  bullet('All database operations must be handled asynchronously using async/await to avoid blocking the Node.js Event Loop.'),
  bullet('The category field must be indexed in MongoDB so category-filtered queries remain efficient at any collection size.'),
  h2('5.2 Reliability'),
  bullet('The application must exit with a non-zero exit code if the initial MongoDB connection fails, enabling process managers (e.g., PM2) to restart it.'),
  bullet('Every controller path must terminate with res.json() or res.send() to prevent client requests from hanging indefinitely.'),
  h2('5.3 Security'),
  bullet('The MongoDB connection URI and server port must be stored in a .env file, never hard-coded in source files.'),
  bullet('The .env file and node_modules/ directory must be excluded from version control via .gitignore.'),
  h2('5.4 Maintainability (DRY Principle)'),
  bullet('A single database connection module (src/config/db.js) must be imported wherever a connection is needed.'),
  bullet('Business logic must live exclusively in the service layer, not scattered across controllers or routes.'),
  h2('5.5 Code Readability'),
  bullet('All functions must use descriptive names (e.g., getRecipeById, not fn2).'),
  bullet('Comments explain why non-obvious decisions were made (e.g., why runValidators: true is required on update operations).'),
  h2('5.6 Error Handling'),
  bullet('A global error-handling middleware in server.js catches all errors forwarded by controllers via next(err).'),
  bullet('The global handler reads err.status (set by the service layer) and sends the correct HTTP status code.'),
  bullet('Unhandled server errors default to 500 Internal Server Error.'),
];

// ─── Section 6 ────────────────────────────────────────────────────────────────
const section6 = [
  spacer(),
  h1('6. Database Design'),
  h2('6.1 Connection Details'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Property', 30), thCell('Value', 70)] }),
      new TableRow({ children: [tdCell('Host', 30), codeCell('localhost')] }),
      new TableRow({ children: [tdCell('Port', 30, true), codeCell('27017')] }),
      new TableRow({ children: [tdCell('Database', 30), codeCell('globalKitchen')] }),
      new TableRow({ children: [tdCell('Collection', 30, true), codeCell('recipes')] }),
      new TableRow({ children: [tdCell('Connection String', 30), codeCell('mongodb://localhost:27017/globalKitchen')] }),
    ],
  }),
  spacer(),
  h2('6.2 Document Schema'),
  code('{'),
  code('  "_id":          ObjectId  (auto-generated),'),
  code('  "title":        String,'),
  code('  "ingredients":  [String, String, ...],'),
  code('  "instructions": String,'),
  code('  "cookingTime":  Number  (minutes),'),
  code('  "difficulty":   "Easy" | "Medium" | "Hard",'),
  code('  "category":     String,'),
  code('  "createdAt":    Date    (auto-generated),'),
  code('  "updatedAt":    Date    (auto-updated)'),
  code('}'),
  spacer(),
  h2('6.3 Sample Document'),
  code('{'),
  code('  "_id": "6a09aa975984aad59ef7fa0e",'),
  code('  "title": "Jollof Rice",'),
  code('  "ingredients": ["rice","tomatoes","onion","scotch bonnet","chicken stock"],'),
  code('  "instructions": "Blend tomatoes and pepper. Fry the paste in oil...",'),
  code('  "cookingTime": 60,'),
  code('  "difficulty": "Medium",'),
  code('  "category": "West African",'),
  code('  "createdAt": "2026-05-17T11:39:11.208Z",'),
  code('  "updatedAt": "2026-05-17T11:39:11.208Z"'),
  code('}'),
  spacer(),
  h2('6.4 Indexes'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Field', 33), thCell('Index Type', 34), thCell('Reason', 33)] }),
      new TableRow({ children: [codeCell('_id'), tdCell('Unique (default)', 34), tdCell('Auto-created by MongoDB on every document', 33)] }),
      new TableRow({ children: [codeCell('category'), tdCell('Ascending (1)', 34, true), tdCell('Supports the ?category= filter on GET /recipes', 33, true)] }),
    ],
  }),
  spacer(),
  h2('6.5 Seed Data'),
  p('The seed.js script inserts the following five documents into the globalKitchen.recipes collection:'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Title', 35), thCell('Category', 25), thCell('Difficulty', 20), thCell('Cook Time', 20)] }),
      ...([
        ['Jollof Rice',           'West African', 'Medium', '60 min'],
        ['Spaghetti Carbonara',   'Italian',      'Easy',   '30 min'],
        ['Egusi Soup',            'West African', 'Hard',   '90 min'],
        ['Chicken Tikka Masala',  'Indian',       'Medium', '50 min'],
        ['Beef Tacos',            'Mexican',      'Easy',   '20 min'],
      ]).map(([t, c, d, ct], i) => new TableRow({
        children: [tdCell(t, 35, i%2===0), tdCell(c, 25, i%2===0), tdCell(d, 20, i%2===0), tdCell(ct, 20, i%2===0)],
      })),
    ],
  }),
];

// ─── Section 7 ────────────────────────────────────────────────────────────────
const section7 = [
  spacer(),
  h1('7. API Specification'),
  p('Base URL: http://localhost:3000'),
  spacer(),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Method', 12), thCell('Endpoint', 30), thCell('Description', 58)] }),
      ...([
        ['GET',    '/recipes',       'Retrieve all recipes (supports ?category= filter)'],
        ['POST',   '/recipes',       'Create a new recipe'],
        ['GET',    '/recipes/:id',   'Retrieve a single recipe by MongoDB ObjectId'],
        ['PATCH',  '/recipes/:id',   'Partially update specific fields of a recipe'],
        ['DELETE', '/recipes/:id',   'Permanently remove a recipe'],
      ]).map(([m, e, d], i) => new TableRow({
        children: [tdCell(m, 12, i%2===0), codeCell(e), tdCell(d, 58, i%2===0)],
      })),
    ],
  }),
  spacer(),
  h2('7.1 GET /recipes'),
  bold('Query Parameters'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Parameter', 25), thCell('Type', 20), thCell('Required', 15), thCell('Description', 40)] }),
      new TableRow({ children: [codeCell('category'), tdCell('String', 20), tdCell('No', 15), tdCell('Filters results to the given category', 40)] }),
    ],
  }),
  spacer(),
  bold('Response — 200 OK'),
  code('['),
  code('  {'),
  code('    "_id": "6a09aa975984aad59ef7fa0f",'),
  code('    "title": "Spaghetti Carbonara",'),
  code('    "ingredients": ["spaghetti","eggs","pancetta","parmesan","black pepper"],'),
  code('    "instructions": "Cook pasta al dente...",'),
  code('    "cookingTime": 30,'),
  code('    "difficulty": "Easy",'),
  code('    "category": "Italian",'),
  code('    "createdAt": "2026-05-17T11:39:20.217Z",'),
  code('    "updatedAt": "2026-05-17T11:39:20.217Z"'),
  code('  }'),
  code(']'),
  spacer(),
  h2('7.2 POST /recipes'),
  bold('Request Body (JSON) — all fields required'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Field', 30), thCell('Type', 30), thCell('Constraints', 40)] }),
      ...([
        ['title',        'String',           'Required, non-empty'],
        ['ingredients',  'Array of Strings', 'Required, at least one item'],
        ['instructions', 'String',           'Required, non-empty'],
        ['cookingTime',  'Number',           'Required, minimum 1'],
        ['difficulty',   'String',           'Required: Easy | Medium | Hard'],
        ['category',     'String',           'Required, non-empty'],
      ]).map(([f, t, c], i) => new TableRow({
        children: [codeCell(f), tdCell(t, 30, i%2===0), tdCell(c, 40, i%2===0)],
      })),
    ],
  }),
  spacer(),
  bold('Responses'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Status', 20), thCell('Description', 80)] }),
      new TableRow({ children: [tdCell('201 Created', 20), tdCell('Recipe created; returns the saved document with _id and timestamps', 80)] }),
      new TableRow({ children: [tdCell('400 Bad Request', 20, true), tdCell('Validation failed — missing field or invalid value', 80, true)] }),
    ],
  }),
  spacer(),
  h2('7.3 PATCH /recipes/:id'),
  p('Partially updates an existing recipe. Only include the fields you want to change.'),
  bold('Responses'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Status', 20), thCell('Description', 80)] }),
      new TableRow({ children: [tdCell('200 OK', 20), tdCell('Returns the updated recipe document', 80)] }),
      new TableRow({ children: [tdCell('400 Bad Request', 20, true), tdCell('Validation failed on supplied fields', 80, true)] }),
      new TableRow({ children: [tdCell('404 Not Found', 20), tdCell('No recipe matches the given ID', 80)] }),
    ],
  }),
  spacer(),
  h2('7.4 DELETE /recipes/:id'),
  bold('Responses'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Status', 20), thCell('Description', 80)] }),
      new TableRow({ children: [tdCell('200 OK', 20), tdCell('{ "message": "Recipe deleted successfully" }', 80)] }),
      new TableRow({ children: [tdCell('404 Not Found', 20, true), tdCell('No recipe matches the given ID', 80, true)] }),
    ],
  }),
];

// ─── Section 8 ────────────────────────────────────────────────────────────────
const section8 = [
  spacer(),
  h1('8. Error Handling'),
  p('All errors are caught in controllers and passed to the global error handler via next(err). The handler reads the err.status property and responds accordingly.'),
  h2('8.1 Error Response Format'),
  code('{'),
  code('  "error": "Descriptive error message"'),
  code('}'),
  spacer(),
  h2('8.2 Standard Error Codes'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('HTTP Status', 25), thCell('Scenario', 75)] }),
      ...([
        ['400 Bad Request',          'Missing required field, invalid enum value, non-positive cooking time'],
        ['404 Not Found',            'Recipe ID does not exist in the database'],
        ['500 Internal Server Error','Unexpected server-side failure not caught by the service layer'],
      ]).map(([s, d], i) => new TableRow({
        children: [tdCell(s, 25, i%2===0), tdCell(d, 75, i%2===0)],
      })),
    ],
  }),
];

// ─── Section 9 ────────────────────────────────────────────────────────────────
const section9 = [
  spacer(),
  h1('9. Environment & Configuration'),
  p('The application reads configuration from a .env file in the project root. This file must never be committed to version control.'),
  h2('9.1 Required Variables'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('Variable', 25), thCell('Example Value', 40), thCell('Description', 35)] }),
      new TableRow({ children: [codeCell('PORT'), codeCell('3000'), tdCell('Port the Express server listens on', 35)] }),
      new TableRow({ children: [codeCell('MONGODB_URI'), codeCell('mongodb://localhost:27017/globalKitchen'), tdCell('Full MongoDB connection string', 35)] }),
    ],
  }),
  spacer(),
  h2('9.2 .env File Content'),
  code('PORT=3000'),
  code('MONGODB_URI=mongodb://localhost:27017/globalKitchen'),
  spacer(),
  p('For MongoDB Atlas, replace the URI with your Atlas connection string:'),
  code('MONGODB_URI=mongodb+srv://<username>:<password>@cluster0.mongodb.net/globalKitchen'),
];

// ─── Section 10 ────────────────────────────────────────────────────────────────
const section10 = [
  spacer(),
  h1('10. Constraints & Assumptions'),
  new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({ children: [thCell('#', 5), thCell('Constraint / Assumption', 95)] }),
      ...([
        ['1', 'The API is a backend service only; no frontend or authentication is in scope'],
        ['2', 'All data is exchanged in JSON format'],
        ['3', 'Clients are responsible for providing valid MongoDB ObjectIds for :id parameters'],
        ['4', 'The API does not implement pagination; all matching recipes are returned in one response'],
        ['5', 'No user accounts or authorisation are required for this version'],
        ['6', 'The difficulty field is restricted to Easy, Medium, or Hard'],
        ['7', 'cookingTime is stored and interpreted in minutes'],
        ['8', 'MongoDB must be running and accessible on localhost:27017 before the server starts'],
        ['9', 'The seed.js script clears all existing recipes before inserting sample data'],
        ['10','The queries.mongodb file is for reference and manual testing only — not production code'],
      ]).map(([n, c], i) => new TableRow({
        children: [tdCell(n, 5, i%2===0), tdCell(c, 95, i%2===0)],
      })),
    ],
  }),
  spacer(),
  spacer(),
  new Paragraph({
    children: [new TextRun({ text: 'End of Document', italics: true, color: '999999', size: 20 })],
    alignment: AlignmentType.CENTER,
  }),
];

// ─── Assemble & write ─────────────────────────────────────────────────────────

const doc = new Document({
  styles: {
    default: {
      document: {
        run: { font: 'Calibri', size: 22, color: BLACK },
      },
    },
    paragraphStyles: [
      {
        id: 'Heading1',
        name: 'Heading 1',
        basedOn: 'Normal',
        next: 'Normal',
        run: { bold: true, size: 32, color: BRAND },
      },
      {
        id: 'Heading2',
        name: 'Heading 2',
        basedOn: 'Normal',
        next: 'Normal',
        run: { bold: true, size: 26, color: '2E4057' },
      },
      {
        id: 'Heading3',
        name: 'Heading 3',
        basedOn: 'Normal',
        next: 'Normal',
        run: { bold: true, size: 22, color: '404040' },
      },
    ],
  },
  sections: [{
    properties: {
      page: {
        margin: {
          top:    convertInchesToTwip(1),
          right:  convertInchesToTwip(1),
          bottom: convertInchesToTwip(1),
          left:   convertInchesToTwip(1),
        },
      },
    },
    children: [
      ...titlePage,
      ...section1,  spacer(),
      ...section2,  spacer(),
      ...section3,  spacer(),
      ...section4,  spacer(),
      ...section5,  spacer(),
      ...section6,  spacer(),
      ...section7,  spacer(),
      ...section8,  spacer(),
      ...section9,  spacer(),
      ...section10,
    ],
  }],
});

Packer.toBuffer(doc).then((buffer) => {
  fs.writeFileSync('the global kitchen SRS.docx', buffer);
  console.log('Saved: the global kitchen SRS.docx');
});
