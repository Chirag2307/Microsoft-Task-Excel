## ReportPilot React – Excel Add-in (Taskpane)

A React-based Office add-in for Excel that provides a task pane with three core workflows:

- Manual Data Entry: Type a value and target cell; insert into the sheet
- Fetch Selected Cell Data: Show the currently selected cell’s address and value
- Fetch From API: Fetch JSON from DummyJSON and insert into the selected cell

### Prerequisites

- Node.js 18+ and npm
- Excel (Desktop recommended) or Excel on the web
- Office Add-in tooling is installed via this repo’s dev dependencies

### Install

```bash
npm install
```

### Run the Add-in (Development)

This uses the debug tooling to start a local dev server and sideload the add-in into Excel.

```bash
npm run start
```

- If prompted, choose Excel Desktop (default) or web, depending on your environment.
- The dev server runs on port 3000 by default (see `package.json → config.dev_server_port`).

To stop the session:

```bash
npm run stop
```

### Build

Create a production build:

```bash
npm run build
```

Or a development build:

```bash
npm run build:dev
```

### Validate Manifest

```bash
npm run validate
```

### Lint / Format

```bash
npm run lint
npm run lint:fix
npm run prettier
```

### Features and Usage

Once the task pane opens in Excel:

- Manual Data Entry
  - Click “Manual Data Entry”
  - Enter the value and the cell address (e.g., `A1`)
  - Click Submit to write into the sheet

- Fetch Selected Cell Data
  - Click “Fetch Selected Cell Data”
  - Select a single cell in the worksheet
  - Click Fetch to display the cell address and value on the page

- Fetch From API
  - Click “Fetch From API”
  - Enter a DummyJSON endpoint (e.g., `https://dummyjson.com/users/1`)
  - Click “Fetch and Insert”
  - The JSON is fetched and written directly into the currently selected cell

Notes:
- Ensure a single cell is selected in Excel before inserting.
- If the response is large, Excel may truncate cell contents. Consider writing to a new sheet for large payloads.

### Project Structure

- `src/taskpane/components/App.tsx` – View switching and wiring for pages
- `src/taskpane/components/Header.tsx` – Header with navigation buttons
- `src/taskpane/components/DataEntry.tsx` – Manual entry page
- `src/taskpane/components/CellFetcher.tsx` – Selected cell data page
- `src/taskpane/components/ApiFetcher.tsx` – API fetch-and-insert page
- `src/taskpane/index.tsx` – Task pane bootstrapping

### Troubleshooting

- Add-in doesn’t appear in Excel:
  - Ensure Excel is updated and you’re signed in
  - Try `npm run start` again and watch for errors
- Can’t insert into sheet:
  - Select a single cell and press Esc/Enter to exit cell edit mode
  - Excel on the web may behave differently; try Desktop
- HTTPS/Network issues:
  - Corporate networks may block dev certs; install dev certs via `office-addin-dev-certs`

### License

MIT


npm run start -- web --document https://eqipwork-my.sharepoint.com/:x:/g/personal/mssupport_eqipwork_onmicrosoft_com/Ef2uDs_2G2tBkCA7Fjc3_nwBO4UyHRS2no2xDSwrS_Z9yw?e=MqLpfe


