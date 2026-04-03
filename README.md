# Word Agent

A minimal Office.js add-in that turns Microsoft Word into a Cursor-like editing surface for selected text.

## What it does

- Reads the current Word selection.
- Sends the selection plus instruction and context to an AI backend.
- Shows a preview in the task pane and highlights a temporary in-document preview block in Word.
- Applies the rewrite only after the user accepts it.

## Local run

1. Install Node.js 18 or newer.
2. Install dependencies:

```bash
npm install
```

3. Run the bootstrap step to install and trust the localhost development certificate:

```bash
npm run bootstrap
```

4. Copy `.env.example` to `.env` and set your AI credentials.

```bash
copy .env.example .env
```

The server automatically loads `.env` on startup. Keep secrets only in `.env`.
5. Start the server:

```bash
npm start
```

## AI configuration

The backend uses OpenAI-compatible chat completions by default.

Default Gemini setup:

- `AI_API_KEY=<your Gemini API key>`
- `AI_BASE_URL=https://generativelanguage.googleapis.com/v1beta/openai`
- `AI_MODEL=gemini-2.5-flash`

Alternative providers:

- `OpenAI`: `AI_BASE_URL=https://api.openai.com/v1`
- `Ollama`: `AI_BASE_URL=http://localhost:11434/v1`
- `Hugging Face`: `AI_BASE_URL=https://api-inference.huggingface.co/v1`

Do not commit `.env` to source control.

## HTTPS for sideloading

Office add-ins typically work best over HTTPS. The server now prefers the trusted certificate created by `npm run bootstrap`.

If you want to use a custom local cert and key instead, set:

- `HTTPS_KEY_PATH`
- `HTTPS_CERT_PATH`

Then restart the server. The manifest points to `https://localhost:3000`.

If you need to temporarily run without HTTPS for debugging, set `WORD_AGENT_FORCE_HTTP=1` before starting the server. That mode is not suitable for sideloading.

## Sideloading into Word

1. Start the server.
2. Open Word.
3. Sideload `manifest.xml` as a document add-in.
4. Open the add-in from the Home ribbon.
5. Click `Open with Word` if you want Word to restore the pane on future document opens.
6. Select text, enter an instruction, and generate an edit.
7. Review the highlighted preview directly in the document.
8. Accept to apply the change, or Reject to remove the preview block.

## Bootstrap workflow

Use this when setting up a fresh machine:

```bash
npm install
npm run bootstrap
npm start
```

If `npm run bootstrap` succeeds, Word should be able to load the task pane from `https://localhost:3000` without a certificate warning.

## Embedded behavior

The add-in is still a task pane, so it lives inside Word rather than as a separate window. If your Word build supports `Office.addin.setStartupBehavior`, the `Open with Word` button will ask Word to reopen the pane when the document opens next time. If that API is unavailable, the add-in still works from the ribbon, but it will not auto-open.

## Current scope

This is an MVP scaffold.

- Selection-based edits only.
- Preview before writeback.
- No tracked-changes mapping yet.
- No full-document autonomous editing yet.
