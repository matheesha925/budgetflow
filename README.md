# BudgetFlow — Backend + Frontend

A personal budget tracker with a Node.js REST API and a dark-themed web UI.

## Quick start

```bash
npm install
npm start
```

Then open **http://localhost:3000** in your browser.

## API reference

| Method | Endpoint | Description |
|--------|----------|-------------|
| GET | `/api/health` | Server status |
| GET | `/api/summary` | Totals, savings rate, category breakdown, timeline |
| GET | `/api/entries` | All entries (supports `?type=income\|expense&from=YYYY-MM-DD&to=YYYY-MM-DD&limit=N&offset=N`) |
| POST | `/api/entries` | Add an entry |
| GET | `/api/entries/:id` | Get one entry |
| PUT | `/api/entries/:id` | Update an entry |
| DELETE | `/api/entries/:id` | Delete an entry |
| DELETE | `/api/entries` | Clear all entries |

### POST /api/entries body

```json
{
  "type": "income",
  "name": "Weekly salary",
  "amount": 14000,
  "category": "Salary",
  "date": "2026-06-29"
}
```

- `type` — `"income"` or `"expense"` (required)
- `name` — description (required)
- `amount` — positive number (required)
- `category` — must match a valid category for the type (required)
- `date` — YYYY-MM-DD (optional, defaults to today)

### Income categories
Salary, Freelance, Business, Gift, Other

### Expense categories
Food, Rent, Transport, Mobile, Entertainment, Shopping, Health, Savings, Other

## Data storage

All data is saved to `data.json` in the project folder (auto-created on first run).
No database setup needed.

## Project structure

```
budgetflow/
├── server.js        ← Express REST API
├── data.json        ← Auto-created database file
├── package.json
├── README.md
└── public/
    └── index.html   ← Frontend app
```
