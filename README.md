# Google Drive Comments Extractor

A Google Apps Script that extracts all comments (and replies) from a Google Doc into a Google Sheet.

## Features

- Extracts comments and threaded replies from any Google Doc you have access to
- Writes results to a `Comments` sheet with columns: Quoted Text, Comment / Reply, Author, Created, Doc URL, Doc ID
- Supports pagination (handles docs with many comments)
- Optional daily auto-refresh via a time-based trigger

## Setup

1. Open (or create) a Google Sheet
2. Go to **Extensions → Apps Script**
3. Delete any existing code and paste in the contents of `Code.gs`
4. Paste the contents of `appsscript.json` into the `appsscript.json` file in the Apps Script editor (enable it via **Project Settings → Show "appsscript.json" manifest file**)
5. Save and reload the Sheet — a **Comments Extractor** menu will appear

## Usage

### Extract comments manually

1. Click **Comments Extractor → Extract from URL…**
2. Paste a Google Doc URL (e.g. `https://docs.google.com/document/d/…`) or just the document ID
3. Click **Extract** — results are written to the `Comments` sheet

### Schedule a daily refresh

1. Extract at least one doc first (so the script knows which docs to watch)
2. Click **Comments Extractor → Schedule daily refresh**
3. The script saves the list of doc URLs from the sheet and refreshes them every day at ~7 AM

To stop the schedule: **Comments Extractor → Remove schedule**

## Permissions

On first run, Google will ask you to authorize the following scopes:

| Scope | Reason |
|---|---|
| `drive.readonly` | Read comments from Google Docs |
| `spreadsheets` | Write results to the Sheet |
| `script.scriptapp` | Create/delete time-based triggers |
| `script.container.ui` | Show the dialog menu |
| `script.external_request` | Call the Drive REST API |

## Output columns

| Column | Description |
|---|---|
| Quoted Text | The passage of text the comment is anchored to |
| Comment / Reply | The comment body (replies are indented with ↳) |
| Author | Display name of the commenter |
| Created | Timestamp the comment or reply was created |
| Doc URL | The URL that was passed in |
| Doc ID | The parsed Google Doc ID |
