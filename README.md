# AI Lead Manager for Google Sheets

Demo project. A small business gets customer messages through a Google Form. This script turns
each message into a row a manager can act on: category, urgency, expected value, product, phone,
a one-line summary and a reply draft. The manager gets a Telegram alert, reads the draft in the
sheet, edits it if needed and sets the status to `Approved`. Only then the reply is emailed.

```
Google Form -> "Leads" sheet -> Apps Script -> LLM (Gemini or OpenAI)
                                     |-> row filled in, status "Needs review"
                                     |-> Telegram alert with a link to the row
manager sets "Approved" -> reply is emailed -> status "Sent"
```

## What is inside

- **Two LLM providers behind one function.** `LLM_PROVIDER` is `gemini` or `openai`; the rest of
  the code does not know which one answered.
- **The model's answer is never trusted.** Category must be from the list in the Settings sheet,
  urgency and value from fixed lists, lengths are capped, and text that starts with `=`, `+`, `-`
  or `@` is written as plain text so a customer cannot plant a formula in the sheet.
- **A person approves every reply.** The script never emails a customer by itself.
- **Errors stay visible.** A failed row gets status `Error` with the reason next to it, the run
  goes on, and everything is written to the Log sheet. Rate limits and server errors are retried
  up to 3 times, a wrong key or a bad request is not.
- **Safe to run twice.** Rows with a status are skipped, a script lock stops two runs from
  handling the same row, and a reply marked `Sent` is not sent again.
- **Failed rows can be retried** from the menu (`Retry failed rows`) once the cause is fixed.
- **Settings without code.** Business description, categories, reply tone and signature are
  cells in the Settings sheet.
- **Keys in Script Properties**, not in the sheet and not in the code. The Gemini key goes in a
  header, not in the URL.
- **Dashboard sheet** with counts: waiting for review, urgent and not answered, by category.

## Setup

1. Create a Google Sheet, open Extensions > Apps Script and paste `Code.gs`.
2. Project Settings > Script Properties:
   - `LLM_PROVIDER`: `gemini` or `openai`
   - `GEMINI_API_KEY` or `OPENAI_API_KEY`
   - `LLM_MODEL` (optional)
   - `TELEGRAM_BOT_TOKEN`, `TELEGRAM_CHAT_ID` (optional, for alerts)
3. Reload the sheet. In the `Lead Manager` menu run `Set up sheets`, then `Install triggers`.
4. Run `Create intake form`: it makes a Google Form (Name, Email, Message) and turns its answers
   tab into the `Leads` sheet. To try the flow without a form, run `Add demo leads` and then
   `Process new leads`.

`Set up sheets` switches the spreadsheet locale to `en_US`, because the Dashboard formulas use
commas as separators. By default the script calls `gemini-3.5-flash-lite` and falls back to `gemini-3.5-flash` when the
first one is overloaded. `LLM_MODEL` takes one model or several separated by commas.

If an API call hangs and Google stops the run, the row keeps a `started, try N` note. After three
such runs the row gets status `Error` and the rest of the queue goes on.

## Tests

```
node test.js
```

The tests run `Code.gs` in Node against a fake spreadsheet, a fake LLM API, fake Telegram and
fake mail. They cover both providers, bad model answers, retries, formula injection, the lock,
approval and double sending.
