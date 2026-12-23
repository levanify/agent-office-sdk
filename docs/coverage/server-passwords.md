# Passwords on the server

This continues SH-72 and DO-65 for every client of the server. A person
can upload a workbook, document or deck that Office locked with a
password, and take a locked copy of any file that they may download.

## Where a password may go

A password is typed by a person into our own page, or sent by a host
program in the body of an HTTPS request. It is used once, in a file
worker, and forgotten. It is never part of an action, so it cannot reach
the database, history, an approval, a retry record, a link, a log, a
refusal, an audit entry or an agent. No MCP tool takes one.

## Open a locked upload · SH-72, DO-65

1. The upload arrives as before and stays locked.
2. create answers password_needed. The message holds the address of the
   page on which the same person enters the password, and tells an agent
   not to ask for it in a chat. Nothing was made, so the same changeId
   can be sent again.
3. POST /v1/uploads/:id/password with the password in a JSON body opens
   the file and replaces the locked upload. The page
   /uploads/:id/password does the same for a person without the app. The
   session must belong to the person who uploaded the file, may not be
   read-only and may not be made for another address, such as MCP. The
   locked bytes go with the daily clean-up of files nobody needs.
4. create then works as for any upload, also for a file that comes back
   from Office with changes.

An upload that is open already answers done, so a retry after a lost
answer is safe. The file on the server is no longer locked, and the
download of the original gives the opened file. The page says so.

## Take a locked copy · SH-72, DO-65

download gives its usual single-use address. POST to that address with
/password added and the password in the body gives the same copy, locked.
/downloads/:id/password is the page for a person. Its address stands in
the reply of download as protectUrl for a workbook, document or deck in
an Office format, so that an agent can pass it on.

The copy holds what the same download gives this role, and rights are
checked again when the copy is taken. A refused password does not use up
the address. The locked bytes are checked before they leave, and they
are not stored. Opening the page does not use up the address either, so
it works until the copy is taken or the address ends. Whoever holds it
can take the copy until then, as with the ordinary address.

## Refusals

wrong_password, a missing or empty password, more than 255 characters, a
file that has no password form, damaged or shortened protection, unknown
encryption and too much key derivation work are refused as answers.
Tries are limited for one file and for one network address. They count
only for somebody who may use the file, so nobody else can use them up.
The words of
a refusal never repeat what was sent.

## In the app

A locked upload opens a dialog that asks for its password, says when it
was wrong and keeps the upload for the next try. Leaving the dialog
makes no file. The download menu offers the Office file with a password,
asks for it twice, and shows the same warnings about old numbers first.

## Checks

Independent files from the Node writer in the checks go in, and its
reader opens what comes out. The cases cover the installed SDK client,
HTTP and MCP, a viewer, an outsider, another person of the same
organisation, a read-only and an agent session, a wrong password, a
retry, the limit on tries, damaged and unknown files, and a search for
the password in every table, stored file, report and reply. A browser
case uploads, fails once, opens, and downloads a locked copy.
