# Deploy to Render

This project is a Node.js web service that serves the website files and the API from `server.js`.

## Local check

```powershell
npm install
npm start
```

Open:

```text
http://localhost:3000
```

## Render settings

- Service type: Web Service
- Runtime: Node
- Build command: `npm install`
- Start command: `npm start`
- Node version: `24.14.1` from `.node-version`

## Important SQLite note

The included `joris_group.db` file is deployed together with the project. On Render Free, filesystem changes can be lost after restart or redeploy, so newly created orders are suitable for demonstration but should not be treated as durable production data. For persistent data, use a paid Render disk or move the database to PostgreSQL/Railway Volume.
