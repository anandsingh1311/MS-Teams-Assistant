# Teams Action Agent

A local web app that syncs recent Microsoft Teams chats through Microsoft Graph, summarizes them with the OpenAI API, and keeps a visible list of items that appear pending on you.

## Run it

```bash
npm start
```

Open http://localhost:3000.

You can either set `OPENAI_API_KEY` before starting the server, or paste an OpenAI API key into the UI. The Microsoft Teams access token is pasted into the UI and sent only to the local server for sync requests.

## Microsoft token requirements

Use a Microsoft Graph access token for the signed-in Teams user. The token needs permissions that can read your profile, chats, and chat messages, typically:

- `User.Read`
- `Chat.Read`
- `ChatMessage.Read`

Some tenants require admin consent for chat message permissions.

## What the app does

- Loads available OpenAI models from your API key so you can switch models from the UI.
- Syncs recent Teams chats and messages using Microsoft Graph.
- Produces a concise summary and a pending-on-me task list.
- Provides a chat interface that can answer questions using the synced Teams context and pending-items analysis.

## Privacy notes

This app does not write your Teams token, OpenAI key, chat transcripts, or summaries to disk. Data lives in browser memory and in request bodies while the local server is running.
