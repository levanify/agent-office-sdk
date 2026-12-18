# core

What every file type shares: IDs, edits, changes, undo, the conflict rule, the 13 actions and the live messages.

- `define/` makes edits, actions, types and IDs. Only this folder may create something that lives as long as the program
- `changes/` applies, replays and takes back changes. `OpenArtifact` is a file on the server, `LocalCopy` the same file in a browser
- `actions/` is the public contract, one file for each action
- `messages/` is what browser and server say to each other, and `FileHost`, the one thing an editor gets

It knows no file type, no database, no page and no clock.
