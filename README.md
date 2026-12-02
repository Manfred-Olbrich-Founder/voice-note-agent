# Voice-note agent

A Telegram bot I use every day to capture thoughts on the go. I send it a text or a voice note; it files ideas as notes in Google Docs, turns anything I mean to do into a dated task in ClickUp, and answers questions such as "what's due this week?" from my own tasks and notes.

It runs on Google Apps Script as a web app, with the Claude API doing the thinking.

## What it does

For every message from my own Telegram chat:

1. **Voice notes are transcribed.** Claude can't take audio, so Gemini transcribes the voice note word for word. That is the only thing Gemini does.
2. **Claude reads the message** with my project list and the last few messages of our chat, and replies in a fixed JSON shape: a clean transcript, any tasks (name, project, start and due date, priority), any notes, and any question I asked.
3. **Tasks go to ClickUp**, in the list for that project, with the dates resolved from phrases like "by Friday" or "mid-November".
4. **Notes go to Google Docs**: one running doc per project, or one doc per note for projects such as recipes, where each note stands alone. Every note is also logged in an index sheet.
5. **Questions get an answer** from Claude, using my open ClickUp tasks and recent notes when the question is about my own work, and its own knowledge otherwise.
6. **It replies in Telegram** with what it filed and where.

```mermaid
flowchart LR
    A[Telegram text or voice note] --> B{Voice?}
    B -- yes --> C[Gemini: transcript]
    B -- no --> D
    C --> D[Claude: tasks, notes, question]
    D --> E[ClickUp tasks]
    D --> F[Google Docs notes + index sheet]
    D --> G[Claude: answer]
    E & F & G --> H[Reply in Telegram]
```

## Design decisions

**It only listens to me.** Messages from any chat other than the one in `TELEGRAM_CHAT_ID` are ignored, and the webhook URL carries a secret that is checked on every call.

**Dates are never guessed.** If I don't give a date, the task has none. Relative dates are resolved from today's date in UK time.

**A question is not a task.** When I'm only chatting or thinking aloud, nothing is saved unless I ask it to note something.

**The model's output has a fixed shape.** Claude replies against a JSON schema, so the code can rely on every field being there.

**Each update is handled once.** Telegram can resend an update; a cache and a lock make sure it is processed only once.

**Projects live in a sheet.** I add or rename projects in the Projects tab of the index sheet, not in the code.

## Setting it up

1. Create an Apps Script project and paste in `Code.gs` and `appsscript.json`.
2. In **Project Settings → Script properties**, add `TELEGRAM_TOKEN` (from BotFather), `ANTHROPIC_API_KEY`, `GEMINI_API_KEY`, `CLICKUP_TOKEN` and `DRIVE_FOLDER_ID`. No key is ever written in the code.
3. Run `setup` to create the index sheet and the webhook secret, and `listClickUpLocations` to find your ClickUp list IDs (put them in the Projects tab, and the fallback one in `CLICKUP_DEFAULT_LIST_ID`).
4. Deploy as a web app, put its URL in `WEBAPP_URL`, and run `setWebhook`.
5. Message the bot once: it replies with your chat ID. Add it as `TELEGRAM_CHAT_ID`.
6. Run `testClaude`, then `testMessage`, to check everything end to end.

A code change only goes live after a new deployment version.

## How it was built

I designed and built it with Claude Code. It first ran entirely on Gemini and moved to Claude in December 2026, keeping Gemini only for voice transcription.
