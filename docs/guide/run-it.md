# Run it yourself

Spreadsheets, documents and slide decks work and are tested here, but not every feature has been compared with Microsoft Office. Keep the original of every file that matters. [What version 1 has](../release-1.md) lists the rest.

There are two ways. To work on the code, start it from this repository. For everything else, use the container. Both keep all files on your own computer or server.

## From this repository

You need Bun 1.5.0 and Docker. Docker runs the database. `bun --version` shows which Bun you have. With an older one the server may not start and says nothing about it: this happened with 1.3.14.

```sh
bun install --frozen-lockfile
bun --bun run --filter @office/app build
bun run start
```

The last command prints an owner key. Open http://localhost:4100 and sign in with it. The key is made once and kept in `.local/files/owner-key`, and every start prints it. You are then the only person on this server. For more people, see [who your people are](#who-your-people-are).

The server listens on http://localhost:4100. To use another port, start it with `PORT=4200 bun run start`.

### If it says that your database is of another state

The database on your computer remembers which steps it was made with. If such a step has changed in the code since, or if the database is from a newer state than your code, the server does not start and says so. It names the step and has touched nothing. This happens mostly when you take newer code in the middle of a day's work. The message offers two ways:

- Go back to the code that the database was made with. Your files are all there.
- Begin with an empty database. **This deletes every file that you have in this local office:**

  ```sh
  docker compose down --volumes
  rm -r .local/files
  bun run start
  ```

## With the container

### Make the image

```sh
bun --bun run --filter @office/app build
bun --no-env-file --no-install packaging/packages.mjs
bun --no-env-file --no-install packaging/image.mjs
bun --no-env-file --no-install packaging/bundle.mjs
```

You need [Rust](https://rustup.rs) for this, and nothing else beside what is named above. `packages.mjs` builds the calculation engine and the packages, and checks the licence of every library in them. `image.mjs` builds the image `office-server:0.2.1` and then looks at each file in it. It stops if one does not belong there. `image.mjs` also makes `office-tools:0.2.1`, the same program together with the tools of Postgres, for backups. `bundle.mjs` puts the images, the compose file, some tools and this guide into one archive. Its name ends in `arm64` or `amd64`, the kind of computer it is for.

The image is made for the kind of computer you are on. For a server with an Intel or AMD processor, when you are on a Mac with an Apple processor, do this first:

```
docker pull --platform linux/amd64 oven/bun:1.5.0@sha256:01967713f1169462f5d7a800801b3371a1061262bb44b9425a9049cee5d8eed8
docker pull --platform linux/amd64 postgres:16
bun --no-env-file --no-install packaging/image.mjs --platform linux/amd64
```

We have not tried the amd64 image yet.

### Start it

Copy the archive to the server. It does not need the internet from here on. Docker has to be installed.

```sh
tar -xzf office-0.2.1-arm64.tar.gz
cd office-0.2.1-arm64
docker load --input images.tar
./start.sh
```

The last lines show the owner key with which you sign in. The server makes one only for `localhost`. For any other address, say first [who your people are](#who-your-people-are).

The first start makes a password for the database. It stays in a volume and is never shown. The data is in four volumes: `office-server_database`, `office-server_files`, `office-server_secrets` and `office-server_record`.

### Settings

Write settings into a file called `.env` beside `compose.yaml`, one on each line, and run `./start.sh` again.

| Setting | What it is |
| --- | --- |
| `OFFICE_ADDRESS` | The address that people type, such as `https://office.example.com`. Without it: `http://localhost:4100` |
| `OFFICE_PORT` | The port on this computer. Without it: 4100 |
| `OFFICE_LISTEN` | Who can reach the port. Without it only this computer, `127.0.0.1`. With `0.0.0.0` the whole network |
| `OFFICE_OTHER_ADDRESSES` | The addresses of your own pages that show our workspace, with commas between them |
| `OFFICE_RECORD` | The folder for the [record of what was taken away](#the-record-of-what-was-taken-away). Put it on another disk |
| `AGENT_ACCESS_URL`, `HOST_APP_URL`, `OWNER_KEY` | [Who your people are](#who-your-people-are) |
| `OFFICE_LICENCE_FILE` | The licence file. See below |
| `S3_BUCKET` and four more | [Files in a bucket](#files-in-a-bucket) instead of a folder |

If a setting is wrong, the server does not start, and `start.sh` shows a sentence that says what to change.

To let others in, put a web server with a certificate in front, such as Caddy or nginx. Let it pass on WebSocket connections too, and set `OFFICE_ADDRESS` to the `https` address. Do not open the port to a network without this, because keys and sessions would travel without protection.

### Who your people are

Office keeps no accounts. Set one of these three, and no more than one:

| Setting | Who signs people in |
| --- | --- |
| `AGENT_ACCESS_URL`, `AGENT_ACCESS_ID` and `AGENT_ACCESS_SECRET` | [Agent Access](https://github.com/levanify/agent-access-sdk), one sign-in for several projects. It has the organisations, invitations, groups and connected agents |
| `HOST_APP_URL` and `HOST_APP_SECRET` | Your own application, which Office is part of. [Put it in your app](put-it-in-your-app.md) shows how. The secret has at least 32 characters |
| `OWNER_KEY` | Nobody else. You sign in with this key, and there is nothing to share. It has at least 16 characters |

For Agent Access, [connect Office there first](../../README.md#set-up-agent-access). The three values that you get belong into `.env`.

Without any of them, a server on `localhost` makes an owner key by itself, keeps it beside the files as `owner-key` and prints it at each start. A server with another address does not start.

- Everybody of an organisation in Agent Access can use Office, and an administrator there is one here. Files that you make under "Only me" belong to you and cannot be shared.
- **Whoever leaves an organisation, or whose agent is disconnected, loses access here within about 10 seconds,** also in a file that is open.
- If you change from one of the three to another, people get other IDs, and nobody can open the files from before. Decide before you begin to work.

### Memory and large files

The server keeps the files that people work on in its memory. It lets go of the ones that nobody uses, and opens them again from the database when somebody needs them. No saved change is lost by that.

**Give the server 4 GB, and the two processes that read and write Office files 2 GB each.** `compose.yaml` holds the two processes to 2 GB each and sets no limit for the server. Plan for a computer with 10 GB or more.

With this, the largest workbook that can be changed is about one of these. A workbook with some of each has room for less of each:

- 3.4 million cells with numbers
- 760,000 simple formulas, with half as many numbers beside them
- 1.6 million cells with short texts

Formulas that fill many cells, long formulas and many different styles take more. We tried 101 financial models from a public benchmark, and 95 of them fit. The other 6 are much larger.

| Memory of the server | `OFFICE_WORKER_MEMORY` | Largest workbook that can be changed |
| --- | --- | --- |
| 2 GB | 2048 | 1.9 million numbers |
| 4 GB | 2048 | 3.4 million numbers |
| 4 GB | 4096 | 4.6 million numbers |
| 8 GB | 4096 | 6.8 million numbers |
| 16 GB | 8192 | 13 million numbers |

We calculated these sizes from the memory that real workbooks took. Try your own largest file before you rely on them.

**`OFFICE_WORKER_MEMORY` is how many MB each of the two processes may use** to read or write one file. It is 2048 unless you set it, and goes up to 65536. Raise it together with the memory of the server, because the server holds the file too. The computer needs room for the server and for both processes. A file that needs more is refused, with a sentence that says how much the server and this setting would need. The server itself keeps running.

The server puts away files that nobody has on a screen and opens them again when somebody needs them, so there can be many more files than fit at once.

- **A larger workbook** does not open in the browser. The page offers the download, and people who may edit the file can always take it as it was uploaded. An agent can still read it. For somebody who may only view it, that works up to about 2 million cells. To change it, split it into smaller files. Formulas in it that use today's date keep their last result, and a new Excel copy of it can fail.
- **Sharing or moving a larger workbook** works while it is as it was uploaded. A copy, or a file that was changed here, is refused. Upload it into a workspace that is shared with the right people instead.
- **Opening a very large file takes time.** Most financial models open in one or two seconds, and the largest ones that we tried in 10 to 30 seconds. The server answers other people in between. In our largest test model they waited up to 0.3 seconds. One change in a very large model can still make others wait for some seconds. If you need very large files every day, give them a server of their own.
- **When more large files are in use than fit,** the server closes one and opens the next. With five of them on a server with 4 GB, a change took up to 25 seconds on a busy computer. If there is no room after about a minute, the server says that it is too busy. The browser keeps what was typed and tries again by itself.
- **Reading or writing one file may take two minutes,** and longer when `OFFICE_WORKER_MEMORY` is higher, up to ten minutes. On a busy computer a very large file can take longer than that. Try it again.
- **A formula that asks for too much work is left out.** Its cell keeps the last result, or stays empty, and the reply and the page say so. One formula cannot keep the server busy or fill its memory.

**If the server runs in one container by itself,** as with a cloud service and not with our `compose.yaml`, the two processes run inside that container. The first starts when a file has to be read or written, the second when two come at once, and they stay. The server does not count their memory when it works out its own limit, so plan for both:

| What | Memory of the container |
| --- | --- |
| The least | 4 GB: 2 GB for the server and 2 GB for one process at its limit. Two very large files at once can be too much |
| What we advise | 8 GB: 4 GB for the server and 2 GB for each process |

`OFFICE_WORKER_MEMORY` cannot be lower than 2048. It is the most that a process may take, and it takes much less for small files. There are always up to two processes, and no setting for their number. After a try with small files the server had taken 0.4 GB here, and one process 0.24 GB.

Without a limit for the container, the server uses at most about 60% of the computer's memory while it opens a file. With `mem_limit` it uses at most about 90% of that limit.

### Settings for previews

PDF editing is a preview. Preview means you can use it now, but it may change without our compatibility promise. Do not keep important files in it yet. The [known limits](../release-1.md#preview) are in the list for version 1.

It is off unless you turn it on:

| Setting | What it turns on |
| --- | --- |
| `OFFICE_PDF_PAGES=true` | PDF editing |

With the container, write the setting in the file `.env` beside `compose.yaml` and start it again. It also works with `bun run start` and with the server [as a program](#without-our-container).

### The calculation engine

Workbooks with 1,000 formulas or more are calculated on the server by an engine written in Rust. It is part of the package and the image, and needs no setting. Smaller workbooks, and the page in the browser, use our usual engine. Both give the same numbers. In loops the last digits can differ.

If a workbook gives you trouble, write `OFFICE_RUST_ENGINE=off` in `.env` and start the server again. Then the usual engine calculates everything. Your files stay as they are. Please [tell us](https://github.com/levanify/agent-office-sdk/issues) what happened. When the server starts, it says which engine it uses.

If you start the server from this repository, build the engine once with `bun --no-env-file --no-install packaging/engine.mjs`. It needs [Rust](https://rustup.rs). Without it, the server uses the usual engine.

### Without our container

You can also run the server as a program, with your own Postgres 16. Set `OFFICE_DATABASE` to `postgres://office_owner@localhost:5432/office`, `OFFICE_DATABASE_PASSWORD` or `OFFICE_DATABASE_PASSWORD_FILE`, `OFFICE_FILES` to a folder, `OFFICE_RECORD` to a folder on another disk, and `OFFICE_ADDRESS`. Then run `bun --no-env-file --no-install app/src/server/serve.ts`. `OFFICE_HOST` says who can reach it, and is `127.0.0.1` without a setting.

The user in `OFFICE_DATABASE` has to own the database and needs the right `CREATEROLE`. It does not have to be a superuser. Give each installation a Postgres server of its own, because the names of the roles belong to the whole server. The server makes roles for itself and gives them the same password on the first start. It makes only what is missing, so a second start, or two at once, do no harm.

If the server says that its user has too few rights, another user has made `office_gate` and `office_rows` on this database server. Start with that user, or let it run `grant office_gate, office_rows to office_owner with admin option`. If you change the password of the owner later, change it for `office_app`, `office_door` and `office_work` too.

### A database that others run

Some providers of Postgres write the name of a branch behind each user, as in `office_owner.abc123`. The server puts the same ending behind the names of its own roles, so write the user in `OFFICE_DATABASE` as the provider shows it.

| Setting | What it is |
| --- | --- |
| `OFFICE_DATABASE` | The direct address of the database, usually with port 5432. The server needs it in every case |
| `OFFICE_DATABASE_POOLER` | The address of a pooler such as PgBouncer in transaction mode, usually with port 6432. It is written like `OFFICE_DATABASE`, without the password. Without it, everything goes to the direct address |
| `OFFICE_DATABASE_CONNECTIONS` | How many connections the server opens at most, to both addresses together. Without it 21, and at least 5 |

- **Only the direct address will do** for the two connections with which the server hears what other servers changed (`LISTEN` and `NOTIFY`), and for the work at the start (session locks). `backup`, `restore` and moving an organisation use it too.
- **Everything else may go through the pooler.** Requests, sign-in and work in the background keep nothing on a connection from one transaction to the next.

With 21 connections, 12 are for requests, 4 for sign-in, 3 for work in the background and 2 for the news of other servers. With 5, the first three have one each. That works, and people wait for each other more. The connection for the start is closed before the others open. While a new version takes over from an old one, both have their connections, so the database needs room for twice the number.

If you start the server from your own program, these are `database.pooler` and `database.mostConnections` of `startServer`. There the address of the pooler has the password in it, like `database.owner`.

### Files in a bucket

The server keeps files in a folder. If its disk does not last, let it keep them in S3-compatible storage instead, such as Cloudflare R2 or Amazon S3:

| Setting | What it is |
| --- | --- |
| `S3_BUCKET` | The name of the bucket. With it, `OFFICE_FILES` and `OFFICE_RECORD` are not used |
| `S3_ENDPOINT` | The address of the storage without the name of the bucket, such as `https://ACCOUNT.r2.cloudflarestorage.com` |
| `S3_REGION` | The region. Without it `auto`, which is right for R2 |
| `AWS_ACCESS_KEY_ID`, `AWS_SECRET_ACCESS_KEY` | A key that may read, write, list and delete in this bucket |

Then nothing that has to last is on the disk of the server. The files are under `files/`, and the [record of what was taken away](#the-record-of-what-was-taken-away) is under `record/` in the same bucket. At the start the server writes, reads and deletes a small file under `trial/`, and says what is wrong if that fails.

If you start the server from your own program, give `startServer` a bucket as `files`: `{ bucket, endpoint, region, accessKeyId, secretAccessKey }`. It then holds the record too, and `record` is not used.

- **Give each installation a bucket of its own,** and let nothing else delete in it. The server cleans up by itself.
- **Set `OWNER_KEY`** if you are the only user. With a bucket the server does not make a key.
- **Files are not copied over** when you change from a folder to a bucket. To do it yourself, stop the server and copy the content of the files folder to `files/`. The record of a folder cannot be used in a bucket, so the server says once that the old record is missing, and begins a new one.
- **`backup.sh`, `restore.sh` and the commands that move an organisation work with a folder only.** With a bucket, use the backups of your database. Keep a copy of the bucket for as long as you keep those backups, because the server deletes stored files that nothing needs any more.
- **If you put the database back to an earlier day,** leave the bucket as it is and start the server. It reads the record and takes away again what was taken away since. Unlike after `restore.sh`, links for uploads and downloads and waiting approvals from that day are valid until they end.

## See that it works

This makes two organisations and some files, and tries everything from outside. Use it on a server that is still empty, because the files stay. It needs a server with `HOST_APP_SECRET`, and signs invented people in with it:

```sh
HOST_APP_SECRET=the-secret-of-the-server bun --no-env-file --no-install tools/try.mjs http://localhost:4100
```

With another kind of server, set `TRY_KEY` to the key of an agent instead. Then it does everything except the tries of a second organisation, and says so. The last line says how many checks were good. The tool needs Bun 1.5.0 on the computer where you run it.

## Update

**From 0.1.0-beta.4 or earlier you cannot update.** Office kept accounts then, and this version refuses such a database and leaves it as it is. Download your files with the old version, start this one in a new folder with another `COMPOSE_PROJECT_NAME` in `.env`, and upload them again. The steps below are for later versions.

1. Make a backup with `./backup.sh`.
2. Unpack the new archive beside the old folder. Load its images with `docker load --input images.tar`.
3. Copy `.env`, `settings` and `backups` from the old folder into the new one.
4. Run `./start.sh` in the new folder. Keep the old folder for now.

The data stays where it is, in the volumes. The server brings the database up to date when it starts. People who have a file open are connected again by themselves.

### Go back to the version before

If the new version does not work for you, go back without a backup, and nothing that people have done since is lost. In the old folder:

```sh
./start.sh
```

The old version reads and edits the files as the new one has left them. A file in which somebody used something that only the new version has may not open until you update again. Nothing in it is lost. A part of the app that only the new version has is gone until you update again. After that, update as before: run `./start.sh` in the new folder.

This works for **one version back**, the one that ran right before. We have a drill for it, `bun --no-env-file --no-install packaging/going-back.mjs`: the old version makes files, the new one edits them and makes more, the old one reads every state of all of them, edits and undoes, and then the new one does the same. To go back further, or if the old version does not start, restore the backup. Then the work since the backup is lost.

## The record of what was taken away

A backup remembers who could open what on that day. If somebody has lost access to a file since, a restore would give it back. So the server keeps a record beside the database: a file with one line for each time that somebody lost access or a file was deleted for good. It holds IDs and times, and no names or content. A line is written there first and only then in the database. A restore reads it and takes everything away again before anyone can sign in. Who has left an organisation is not in it, because Agent Access or your application knows that.

Without a setting, the record is in a volume of its own, `office-server_record`. It survives a broken database, and not a broken computer. **Put it on another disk or a network folder before you work with it.** Add this line to `.env`, and run `./start.sh`:

```
OFFICE_RECORD=/mnt/other-disk/office-record
```

If you change this later, run `./backup.sh` right after it. A new record knows nothing of the time before it.

If the server cannot write the record, it does not take access away either, and says that it did not work. So the folder has to be there all the time.

## Back up

```sh
./backup.sh
```

The server goes on while it runs. The backup is a new folder in `backups`, named after the day and the time. It has the database, every stored file and a list with a checksum for each. You can give it another name with `./backup.sh before-the-audit`.

Copy the folder to another computer, with your `.env` and the folder `settings`. On Linux it belongs to user 1000, so copying needs `sudo`. It holds every file. The owner key is not in it.

Do this every night, for example with `cron`. Delete old folders yourself.

## Restore

A restore works on this server and on a new, empty one. On a new one, unpack the archive and load the images first. Do not start it. Put the backup into the folder `backups`, and the record where `OFFICE_RECORD` says. Then:

```sh
./restore.sh backups/2026-12-19-020000
```

It stops the server, looks at each file of the backup, and puts everything in place. It does not open the server. Read what it says, and then run `./start.sh`.

- Links for uploads and downloads end, and nothing that waited for an approval can be approved any more. People and agents stay signed in, because that is not in the backup.
- Whoever has lost access since the backup stays out, and files that were deleted for good since are deleted again. If somebody got access back in the meantime, give it to them once more.
- If something is wrong with the backup, it says so and changes nothing.
- What was on this server before is kept beside it. When you are sure, delete it with `./restore.sh --forget-before`. Until then you need twice the space.

### If it says that it does not know

If the record is missing, cut off or from another installation, the restore stops, says what it cannot know, and changes nothing. Look for the right record first. If there is none, you can say yes:

```sh
./restore.sh backups/2026-12-19-020000 --open-without-knowing
```

Then people who have lost access since the backup may get in again. Whoever has left your organisation stays out all the same. After you start, look at the files that you have stopped sharing since that day.

It also asks when only the small note with the number of the last line is missing. The server keeps that note with its files, so on a new computer it is always missing. If the record was on another disk and the server wrote there until the end, it is complete, and you can say yes.

### If you want everything as it was

Somebody has deleted a file for good by mistake, and you want it back. The restore would delete it again. With `--as-it-was` it gives back all files and everybody's access to them from that day:

```sh
./restore.sh backups/2026-12-19-020000 --as-it-was
```

Try a restore on another computer before you need one.

### Without our container

Use `bun --no-env-file --no-install app/src/server/backup.ts <new folder>` and `bun --no-env-file --no-install app/src/server/restore.ts <folder>` with the same `OFFICE_` settings as for the server. They need `pg_dump` and `pg_restore` of Postgres 16, and the owner of the database needs the right `CREATEDB`. Stop the server yourself before a restore.

## Move an organisation here, or away

One organisation can move from one installation to another, with its files, their history, the folders and who may open what. [Hosting](../hosting.md#how-a-move-goes) says what comes along and what does not.

Two people do this together: an administrator of the organisation, in the app, and whoever looks after the two servers, in a terminal. If you do both, do both parts. People cannot open their files from step 3 until step 7. For a small organisation this is a few minutes of work, so choose a quiet hour.

### Before you begin

- **Both servers run the same version.** In the folder of each one, `docker compose images` shows it. If they differ, update the older one first. [Update](#update) says how.
- **The new server has been started once** with `./start.sh`.
- **Both servers know the same people.** Sharing names people by the ID that Agent Access or your application gave them. So the new server uses the same Agent Access, or the same application, as the old one.
- The organisation must not be there yet. Other organisations may be.
- **Make a backup of both.** [Back up](#back-up) says how.
- **Find out if there are restricted files.** If there are, 7 days pass between step 2 and step 3, so that their owners can say no. A restricted file that should stay behind goes into the bin before step 3.

### Get the command ready, on both servers

Do this in the folder with `compose.yaml`, on the old server and on the new one:

```sh
mkdir -p move
sudo chown 1000 move
alias move='docker compose run --rm --no-deps --volume "$PWD/move:/move" server bun --no-env-file --no-install server/move.js'
move
```

The server runs as user 1000, and the second line lets it write into the folder `move`. With Docker Desktop on a Mac, leave that line out. The last command changes nothing. It shows all steps, and that tells you that it works. The word `move` is known only in this terminal window and only in this folder. In a new window, type the line with `alias` again.

In a command, `/move` is the folder `move` as the server sees it. Type it exactly like that.

Without the container, set the same `OFFICE_` settings as for the server and use `bun --no-env-file --no-install app/src/server/move.ts` in place of `move`, with the path of any folder in place of `/move`. If you work from this repository with `bun run start`, no settings are needed.

### The steps

1. **New server.** Ask for its code, and send the whole text to the administrator. It is not a secret.

   ```sh
   move code
   ```

2. **Old server, in the app.** The administrator opens Settings, goes down to the name of the organisation and chooses "Move to another server". They put in the code and choose "Ask for the move". The page then shows two things: from which day on the copy can be made, and **the ID of the organisation**. Send the ID to whoever looks after the servers. From now on everybody sees a line at the top of the app that says who asked for the move and from when on. An administrator can take it back on the same page with "Do not move".

3. **Old server.** When that day has come, make the copy. Put the ID in the place of `o_123`:

   ```sh
   move out o_123 /move
   ```

   From this moment nobody can open the organisation. There are now two files in the folder `move`: `archive.sealed` with all files, and `keys.sealed` with what opens them.

4. **Carry both files to the folder `move` on the new server,** on two different ways. For example, copy the archive over the network, and carry the keys on a USB stick. Only the new server can open the keys, and the archive is worth nothing without them. The files belong to user 1000, so copying needs `sudo`. On the new server, give them to that user again:

   ```sh
   sudo chown -R 1000 move
   ```

5. **New server.** Read them in.

   ```sh
   move in /move
   ```

   It reads everything and compares it with the archive. It ends with **a receipt**. Nobody can open the organisation yet, on either server.

6. **Old server.** Put in the ID and the receipt:

   ```sh
   move finish o_123 RECEIPT
   ```

   It shows **the opening code**. This is the step that cannot be taken back. The old server keeps a locked copy for 30 days, which nobody can open, and then deletes it.

7. **New server.** Put in the ID and the opening code:

   ```sh
   move open o_123 CODE
   ```

   Everybody signs in at the new address as before.

8. **See that it is right,** then clean up. Sign in as the administrator, open a few files, and look at Settings. Then delete the folder `move` on both servers, and wherever you had the two files in between:

   ```sh
   sudo rm -r move
   ```

Connected agents do not come along. Give them the address of the new server.

### If something goes wrong

Every command says in one sentence what is wrong, and you can call it again. If a server stopped in the middle, start it and call the same command once more.

| What you see or want | What to do |
| --- | --- |
| You want to stop, before step 6 | Old server: `move stay o_123`. People can go on there at once. New server: `move forget o_123` removes what was read. Delete the folder `move`. For another try, make an empty one and begin again at step 3 |
| You want to stop, after step 6 | That is not possible. Go on with step 7 |
| The two servers do not have the same version | Use `move stay` first, so that people can work. Then update, empty the folder `move` on both servers, and begin again at step 3 |
| "Permission denied" for the folder `move` | `sudo chown -R 1000 move` |
| The old server says that nobody has asked for the move, or that it is too early | Step 2 is missing, or its 7 days are not over |
| You have lost the receipt or the opening code | Call the same command again. It shows it once more |
| Somebody cannot open their files on the new server | Look in Agent Access, or in your application, if they belong to the same organisation there and if both servers use it |

## Licence

A copy that was made without a licence key never asks for a licence. A copy for a customer does. It comes with a licence file. Put it into the `settings` folder as `licence.txt`, add this line to `.env`, and run `./start.sh`:

```
OFFICE_LICENCE_FILE=/settings/licence.txt
```

- From 30 days before the end, administrators see a notice in the app, and the server writes it in its log.
- The licence goes on until the last day is over everywhere on earth.
- After that nobody can change files. Opening, searching, downloading, deleting and changing who has access go on as before.
- To renew, replace `licence.txt` and run `docker compose restart server`.
- The server asks nobody outside about the licence. It remembers the latest time it has seen, so setting the clock back does not help. If the clock was wrong and ran ahead, set it right. A jump of more than a day counts only after it has stayed for a day.

### Make licences

This part is for the company that sells the software. Make the keys once, in a folder outside every repository:

```sh
bun --no-env-file --no-install packaging/licence.mjs pair ~/office-licence-keys
bun --no-env-file --no-install packaging/image.mjs --licence-key ~/office-licence-keys/public.pem
bun --no-env-file --no-install packaging/licence.mjs sign acme.licence --key ~/office-licence-keys/private.pem --customer "Acme Ltd" --last-day 2027-12-31
```

Whoever has `private.pem` can make licences. If it is lost, every customer needs a new image.

## What is not possible yet

- More than one server for the same data. Run one.
- Email. The server sends none. Agent Access sends invitations.
- A button for an administrator to say that the clock of the server is right.
- Going back more than one version without a backup.
- Backups that hold only what is new. Each one is a whole copy.
