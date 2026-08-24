# Joris Group Logistics Dashboard

Node.js web application for a logistics company. The project combines a responsive website, fleet monitoring, order request handling, delivery tracking, and an SQLite-backed analytics block.

## Features

- Fleet overview with vehicle status and load indicators
- Order request form with server-side persistence
- Delivery tracking by order code
- Delivery progress and risk analytics
- Static frontend served by a lightweight Node.js HTTP server
- SQLite database stored in the repository for demo and coursework review

## Tech Stack

- Node.js 24
- Built-in `node:sqlite`
- HTML, CSS, JavaScript
- Tailwind CSS CDN
- Font Awesome CDN
- Render deployment config

## Project Structure

```text
.
├── data/
│   └── joris-group.sqlite
├── docs/
│   ├── coursework/
│   ├── database/
│   └── screenshots/
├── public/
│   ├── app.js
│   ├── index.html
│   └── styles.css
├── src/
│   └── server.js
├── .node-version
├── package.json
├── package-lock.json
└── render.yaml
```

## Getting Started

Install dependencies:

```bash
npm install
```

Start the server:

```bash
npm start
```

Open the application:

```text
http://localhost:3000
```

## API Endpoints

- `GET /api/fleet` - returns fleet data and summary statistics
- `POST /api/orders` - creates a new order request
- `GET /api/orders/:code` - returns delivery tracking data for an order
- `GET /api/orders/:code/progress` - returns delivery progress only

## Deployment

The repository includes `render.yaml` for Render Web Service deployment.

Recommended Render settings:

- Runtime: Node
- Build command: `npm install`
- Start command: `npm start`
- Node version: `24.14.1` from `.node-version`

## SQLite Note

The demo database is stored at `data/joris-group.sqlite` and is deployed together with the project. On Render Free, filesystem changes can be lost after a restart or redeploy, so newly created orders are suitable for demonstration only. For durable production data, use a persistent disk or move the database to PostgreSQL.

## Documentation

Additional coursework materials, database screenshots, and the database description are stored in `docs/`.
