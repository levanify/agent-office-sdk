# Run it yourself

There are two ways. To work on the code, start it from this repository. For everything else, use the container. Both keep all files on your own computer or server.

## From this repository

You need Node 22.23 or newer, pnpm 10 and Docker. Docker runs the database.

```sh
pnpm install
pnpm --filter @office/app build
pnpm start
```

The last command prints a link. Open it and make the first account. The link works once. While there is no organisation, every start prints a new link and the old one ends.

The server listens on http://localhost:4100. To use another port, start it with `PORT=4200 pnpm start`.

### If it says that your database is of another state

The database on your computer remembers which steps it was made with. If such a step has changed in the code since, or if the database is from a newer state than your code, the server does not start and says so. It names the step and has touched nothing. This happens mostly when you take newer code in the middle of a day's work. The message offers two ways:

- Go back to the code that the database was made with. Your files are all there.
- Begin with an empty database. **This deletes every account and file that you have in this local office:**

  ```sh
  docker compose down --volumes
  rm -r .local/files
  pnpm start
  ```

## With the container

### Make the image

```sh
pnpm --filter @office/app build
node packaging/packages.mjs
node packaging/image.mjs
node packaging/bundle.mjs
```

`packages.mjs` builds the packages and checks the licence of every library in them. `image.mjs` builds the image `office-server:0.1.0` and then looks at each file in it. It stops if one does not belong there. `bundle.mjs` puts both images, the compose file, some tools and this guide into one archive. Its name ends in `arm64` or `amd64`, the kind of computer it is for.

The image is made for the kind of computer you are on. For a server with an Intel or AMD processor, when you are on a Mac with an Apple processor, do this first:

```
docker pull --platform linux/amd64 node:22-slim
docker pull --platform linux/amd64 postgres:16
node packaging/image.mjs --platform linux/amd64
```

We have not tried the amd64 image yet.

### Start it

Copy the archive to the server. It does not need the internet from here on. Docker has to be installed.

```sh
tar -xzf office-0.1.0-arm64.tar.gz
cd office-0.1.0-arm64
docker load --input images.tar
./start.sh
```

The last lines show the link that makes the first account.

The first start makes a password for the database. It stays in a volume and is never shown. The data is in three volumes: `office-server_database`, `office-server_files` and `office-server_secrets`.

### Settings

Write settings into a file called `.env` beside `compose.yaml`, one on each line, and run `./start.sh` again.

| Setting | What it is |
| --- | --- |
| `OFFICE_ADDRESS` | The address that people type, such as `https://office.example.com`. Without it: `http://localhost:4100` |
| `OFFICE_PORT` | The port on this computer. Without it: 4100 |
| `OFFICE_LISTEN` | Who can reach the port. Without it only this computer, `127.0.0.1`. With `0.0.0.0` the whole network |
| `OFFICE_OTHER_ADDRESSES` | The addresses of your own pages that show our workspace, with commas between them |
| `OFFICE_SIGN_IN_FILE` | The file for sign-in with a company account. See below |
| `OFFICE_LICENCE_FILE` | The licence file. See below |

If a setting is wrong, the server does not start, and `start.sh` shows a sentence that says what to change.

To let others in, put a web server with a certificate in front, such as Caddy or nginx. Let it pass on WebSocket connections too, and set `OFFICE_ADDRESS` to the `https` address. Do not open the port to a network without this, because passwords would travel without protection.

### Without our container

You can also run the server as a program, with your own Postgres 16. Set `OFFICE_DATABASE` to `postgres://office_owner@localhost:5432/office`, `OFFICE_DATABASE_PASSWORD` or `OFFICE_DATABASE_PASSWORD_FILE`, `OFFICE_FILES` to a folder, and `OFFICE_ADDRESS`. Then run `node app/src/server/serve.ts`. `OFFICE_HOST` says who can reach it, and is `127.0.0.1` without a setting.

The user in `OFFICE_DATABASE` has to own the database and needs the right `CREATEROLE`. It does not have to be a superuser. Give each installation a Postgres server of its own, because the names of the roles belong to the whole server. The server makes roles for itself and gives them the same password on the first start. If you change the password of the owner later, change it for `office_app`, `office_door` and `office_work` too.

## See that it works

This makes an account, two organisations and some files, and tries everything from outside. Use it on a server that is still empty, because the files stay.

```sh
node tools/try.mjs "$(docker compose logs --no-log-prefix server | grep -o 'http.*key=.*' | tail -1)"
```

The last line says how many checks were good. The tool needs Node 22 on the computer where you run it.

## Update

Make a backup first. Then load the new images, put the new `compose.yaml` in the place of the old one, and run `./start.sh`. The server brings the database up to date when it starts. People who have a file open are connected again by themselves. You cannot go back to an older version with the same data. To go back, restore the backup.

## Back up

These commands stop the server for a few seconds, so that the database and the files belong together.

```sh
docker compose stop server
docker compose exec -T database pg_dump --username office_owner --format custom office > office.dump
docker compose run --rm --no-deps -T server tar -C /data -cf - files > files.tar
docker compose start server
```

Keep `office.dump` and `files.tar` together, on another computer. You need both. Keep your `.env` and the `settings` folder too.

## Restore

Restore into a new, empty installation of the same version. Start it once, so that it makes its accounts in the database. Then:

```sh
docker compose stop server
docker compose exec -T database pg_restore --username office_owner --dbname office --clean --if-exists < office.dump
docker compose run --rm --no-deps -T server tar -C /data -xf - < files.tar
docker compose up --detach --wait
```

The file `/data/files/gone.txt` lists the organisations that were deleted or have moved away. If the old installation still has it, copy its newest version back after the second command and before the last one. Otherwise somebody who was deleted since the backup comes back.

Everybody signs in as before. Try a restore before you need one.

## Move an organisation here, or away

One organisation can move from one installation to another, with its files, their history, the folders, the people and who may open what. [Hosting](../hosting.md#how-a-move-goes) says what comes along and what does not.

Two people do this together: an administrator of the organisation, in the app, and whoever looks after the two servers, in a terminal. If you do both, do both parts. People cannot open their files from step 3 until step 7. For a small organisation this is a few minutes of work, so choose a quiet hour.

### Before you begin

- **Both servers run the same version.** In the folder of each one, `docker compose images` shows it. If they differ, update the older one first. [Update](#update) says how.
- **The new server has been started once** with `./start.sh`, and its `OFFICE_ADDRESS` is the address that people will use. The links in step 7 are made from it. The organisation must not be there yet. Other organisations may be.
- **Make a backup of both.** [Back up](#back-up) says how.
- **Find out if there are restricted files.** If there are, 7 days pass between step 2 and step 3, so that their owners can say no. A restricted file that should stay behind goes into the bin before step 3.

### Get the command ready, on both servers

Do this in the folder with `compose.yaml`, on the old server and on the new one:

```sh
mkdir -p move
sudo chown 1000 move
alias move='docker compose run --rm --no-deps --volume "$PWD/move:/move" server node server/move.js'
move
```

The server runs as user 1000, and the second line lets it write into the folder `move`. With Docker Desktop on a Mac, leave that line out. The last command changes nothing. It shows all steps, and that tells you that it works. The word `move` is known only in this terminal window and only in this folder. In a new window, type the line with `alias` again.

In a command, `/move` is the folder `move` as the server sees it. Type it exactly like that.

Without the container, set the same `OFFICE_` settings as for the server and use `node app/src/server/move.ts` in place of `move`, with the path of any folder in place of `/move`. If you work from this repository with `pnpm start`, no settings are needed.

### The steps

1. **New server.** Ask for its code, and send the whole text to the administrator. It is not a secret.

   ```sh
   move code
   ```

2. **Old server, in the app.** The administrator opens Settings, goes down to "This organisation" and chooses "Move to another server". They put in the code and choose "Ask for the move". The page then shows two things: from which day on the copy can be made, and **the ID of the organisation**. It begins with `o_`. Send the ID to whoever looks after the servers. From now on everybody sees a line at the top of the app that says who asked for the move and from when on. An administrator can take it back on the same page with "Do not move".

3. **Old server.** When that day has come, make the copy. Put the ID in the place of `o_123`:

   ```sh
   move out o_123 /move
   ```

   From this moment nobody can open the organisation. There are now two files in the folder `move`: `archive.sealed` with all files, and `keys.sealed` with what opens them.

4. **Carry both files to the folder `move` on the new server,** on two different ways. For example, copy the archive over the network, and carry the keys on a USB stick. Only the new server can open the keys, and the archive is worth nothing without them. The files belong to user 1000, so copying needs `sudo`. On the new server, give them to that user again:

   ```sh
   sudo chown -R 1000 move
   ```

5. **New server.** Read them in. This takes two goes, because somebody has to say who comes along.

   ```sh
   move in /move
   ```

   The first time it reads no files. It writes the list `move/people.json`. Open it with `sudo nano move/people.json`. It looks like this:

   ```json
   {
     "organisation": "Acme Foods",
     "approvedBy": "",
     "people": [
       { "person": "p_1", "name": "Ben", "emailBefore": "ben@old.example", "administrator": false, "signsInAs": null },
       { "person": "p_2", "name": "Olga", "emailBefore": "olga@old.example", "administrator": true, "signsInAs": null }
     ]
   }
   ```

   At `signsInAs`, write the email address that each person will sign in with on the new server, in quotation marks. It may be the same as before. Leave `null`, without quotation marks, for whoever does not come along. At least one administrator has to come. Somebody who already belongs to another organisation on the new server needs another address here. At `approvedBy`, the administrator who has checked the list writes their name. Change nothing else, and take nobody out. Then call the same command again:

   ```sh
   move in /move
   ```

   Now it reads everything and compares it with the archive. It ends with **a receipt**. Nobody can open the organisation yet, on either server.

6. **Old server.** Put in the ID and the receipt:

   ```sh
   move finish o_123 RECEIPT
   ```

   It shows **the opening code**. This is the step that cannot be taken back. The old server keeps a locked copy for 30 days, which nobody can open, and then deletes it.

7. **New server.** Put in the ID and the opening code:

   ```sh
   move open /move o_123 CODE
   ```

   It shows one link for each person. Send each one their own. It works once, for 30 days, and only for the address beside it.

8. **See that it is right,** then clean up. Sign in as the administrator, open a few files, and look at Settings. Then delete the folder `move` on both servers, and wherever you had the two files in between:

   ```sh
   sudo rm -r move
   ```

Keys, connected agents and open invitations do not come along. Make new ones in Settings.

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
| `people.json` cannot be read | The sentence says where. Mostly a quotation mark or a comma is missing. If you delete the file, `move in /move` writes a new one |
| Somebody is missing on the new server | They had `null` in the list, so they count as somebody who has left. Invite them in Settings. They come as a new person |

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
node packaging/licence.mjs pair ~/office-licence-keys
node packaging/image.mjs --licence-key ~/office-licence-keys/public.pem
node packaging/licence.mjs sign acme.licence --key ~/office-licence-keys/private.pem --customer "Acme Ltd" --last-day 2027-12-31
```

Whoever has `private.pem` can make licences. If it is lost, every customer needs a new image.

## Sign in with a company account

People can sign in with any service that speaks OpenID Connect, such as Microsoft Entra, Okta or Google.

1. Register an application at your service. Its redirect address is `https://office.example.com/sign-in/back/entra`. Use your own address, and the name that you choose in step 2 in place of `entra`.
2. Make the file `settings/sign-in.json`:

```json
[
  {
    "name": "entra",
    "title": "Sign in with Microsoft",
    "issuer": "https://login.microsoftonline.com/YOUR-TENANT-ID/v2.0",
    "client": "YOUR-CLIENT-ID",
    "secret": "YOUR-CLIENT-SECRET",
    "trustsEmail": true
  }
]
```

3. Add `OFFICE_SIGN_IN_FILE=/settings/sign-in.json` to `.env` and run `./start.sh`.

The file contains a secret. Let only the user who runs the server read it. In the container this is user 1000.

`trustsEmail` is for services that do not say whether an email address was checked. Microsoft Entra does not. Set it only if your own company decides which addresses people have there. An invitation is for an email address, so a wrong address would let the wrong person in.

We have tried this with a test service of our own. We have not tried it with Microsoft, Okta or Google yet.

## What is not possible yet

- More than one server for the same data. Run one.
- Email. The server sends none, so you pass on invitations and links yourself. Someone who forgets a password cannot set a new one.
- A button for an administrator to say that the clock of the server is right.
- Going back to an older version without a backup.
