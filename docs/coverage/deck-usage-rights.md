# SL-54 Usage rights of protected decks

DO-65 opens and writes protected Office files through an encryption provider that the host supplies. Decks use the same session code and the same provider, so this unit does not add a second kind of provider. It opens protected decks through the SDK and adds the rights that a policy gives to each recipient.

## Provider

The provider keeps unlock and lock with a request that carries the name of the file and an opaque key. It may also have a rights part. rights.of says for a file and a key whether that recipient may edit and may export. rights.lock writes the protected file with a usage policy. The provider decides who a key belongs to and stores the policy in or beside the file. No answer means no access. A provider without rights gives every opened file full use, as in DO-65.

A policy is a list of recipients that the provider knows, each with edit and export. exportProtected takes it as its last argument and hands it to rights.lock. When a file with rights is saved without a new policy, rights.lock gets the protected file that was opened, so that the provider can carry its policy on.

## What the SDK enforces

- A recipient without edit can read the deck and its pages. Refuse edits, undo, redo and a protected save with not_allowed, and change nothing.
- A recipient without export gets no unprotected bytes. Refuse the SDK snapshot, as the ordinary Office export already is. Refuse a new policy and another protection, because either would let the recipient pass the file on under other terms.
- Ask for the rights again at every protected save, so that a right that was withdrawn since the file was opened counts.
- Check a new file before returning it. The same key must open it, must restore exactly what was written, and must still have the rights it had, or, under a new policy, some access. Otherwise refuse and return no bytes.
- session.rights tells a host which controls to show.

A failed or unclear answer never widens access. Only the word true gives a right. Text of an error that a provider throws and keys stay out of every refusal.

The SDK cannot stop a screenshot, and page drawings are needed to show the deck, so a host must not offer printing or PDF to a recipient without export. Rights hold for the whole file.

## Verification

Use a provider with real encryption in the checks. Apply a policy for two recipients, open the file as each, and compare every operation. Check that an editor without export keeps the policy when saving, a withdrawn right, a provider that forgets the policy, widens it, fails or has no rights, and an unknown recipient. Compare the source bytes after every refusal.

This is the same boundary as DO-65. No provider is built in. Microsoft Information Protection, uploads and downloads of protected files over HTTP, MCP and the app, and opening the result in PowerPoint need an outside service or a native application and remain open.
