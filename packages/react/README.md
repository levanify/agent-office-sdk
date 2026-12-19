# react

The workspace that sits beside a chat, and that our own app uses.

- `connection/` is the only code in the browser that talks to the server
- `workspace/`, `files/` and `review/` are the screens
- `in-chat/` is the small view that a chat app shows. It talks only to the chat app, through `in-chat/host/`
- `hooks/` and `in-chat/host/` are the only code that touches the page

An editor is downloaded only when a file of its type is opened.
