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

One organisation can move from one installation to another, with its files, their history, the folders, the people and who may open what. Both need the same version. [Hosting](../hosting.md#how-a-move-goes) says what comes along and what does not.

Make a folder that the server may write to, and run the commands in the container:

```sh
mkdir move && sudo chown 1000 move
alias move='docker compose run --rm --no-deps --volume "$PWD/move:/move" server node server/move.js'
move
```

The last command shows all steps. In short:

1. New server: `move code`. An administrator of the organisation puts the code in on the old server, on the page `/organisation/move`.
2. Old server: `move out ORGANISATION /move`. Nobody can open the organisation from then on. Send `archive.sealed` and `keys.sealed` on two different ways.
3. New server: `move in /move`. It writes `people.json`. An administrator fills it in. Then `move in /move` once more. It shows a receipt.
4. Old server: `move finish ORGANISATION RECEIPT`. It shows the opening code.
5. New server: `move open /move ORGANISATION CODE`. It shows one link for each person.

The server may go on running all the time. Afterwards delete the folder on both sides.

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
