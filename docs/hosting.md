# Running it and selling it

Written on 18 December 2026. What runs on one computer is built and tested. Nothing has been set up online, and no account has been opened.

## The path for a customer

| Step | What they do | What they get |
| --- | --- | --- |
| **1. Try** | Sign up on our site, without installing anything | Our own app: their files, the full editors, and a chat with an agent |
| **2a. Build on our service** | Take a paid plan and create an API key | The editors inside their own application, and the API. We run it |
| **2b. Run it themselves** | Buy a licence for the SDK | The same server and editors in their own cloud. Their files never reach us |

**It is one product.** All three use the same server, the same editors and the same [contracts](contracts.md). So what someone liked in the trial is exactly what they buy, and they can move from one way to another and take their files and history along.

## One server, three places

The service is one container. It needs three things around it, and all three are common standards:

| It needs | On this Mac, as built | Hosted by us | Run by a customer |
| --- | --- | --- | --- |
| Postgres | Postgres 16, in Docker | Supabase, in Singapore | Any Postgres with the `pgvector` extension |
| File storage | A folder. The S3 interface is not built yet | [Supabase Storage](https://supabase.com/docs/guides/storage/s3/compatibility), in Singapore | Their own, such as Amazon S3 |
| Someone who signs people in | The server itself, with email address and password | Supabase: Google, Microsoft, email, company sign-on | Their own sign-in |
| Something to run the container | Docker | Cloudflare Containers | Docker, Kubernetes or any container service |
| An AI model | None. Agents connect from outside, and search works by words. The key in `.env` is not used yet | Our key, with a limit for each organisation | Their own key and provider |

**The code never mentions Cloudflare or Supabase by name** outside two small files: one for sign-in, one for deployment. A lint rule keeps it that way. It is what makes the third column possible, and it means that we can leave either company.

## Stage 1: everything on this Mac

- `bun run start` starts the database, storage, sign-in, server and app, and keeps your files. [guide/run-it.md](guide/run-it.md) has the steps. `bun run drive` does the same with invented files, and removes everything at the end.
- No account is needed. The server has its own sign-in, and Postgres runs in Docker. Supabase's local version turned out not to be needed.
- Units 0.1 to 5.1 need nothing else. Only connecting Claude or ChatGPT needs a public address.

## Stage 2: our hosted service

You open the accounts, and I set everything up from files in the repository. Nothing is clicked together by hand, so the live copy can be rebuilt.

| You do | Why |
| --- | --- |
| Open a Cloudflare account on the paid Workers plan, from $5 a month, and sign in to its command line tool on this Mac | It runs the container and serves the app |
| Choose a domain name | It cannot easily change later. ChatGPT [asks for a new plugin](https://developers.openai.com/plugins/deploy/app-review) if it does |
| Open a Supabase account, with a project in the specific region Singapore, not the general one called Asia-Pacific | The region of a project [cannot be changed](https://supabase.com/docs/guides/platform/regions) |
| Register our app with Google and Microsoft | For their sign-in buttons |
| Choose an email service, such as Resend or Amazon SES, and prove that the domain is yours | Supabase's own mail [goes only to members of your team](https://supabase.com/docs/guides/auth/auth-smtp). Without this, nobody outside could sign up |
| Type the secret keys in yourself, where I show you | So that no key passes through a chat |

There are two copies: one for testing, with invented files only, and the live one. **Each first release to the live copy waits for your yes.** Later ones go out once every check passes, to a few customers first.

**What is in Singapore, exactly.** You decided on Singapore. Cloudflare can keep our container [in Asia-Pacific](https://developers.cloudflare.com/containers/concepts/placement/), and no narrower than that. So this is what we can promise, and no more. The same table goes into the terms that customers see:

| What | Where it is kept | Where it is worked on |
| --- | --- | --- |
| Files, history, search entries | Singapore, with Supabase | In the memory of our container, somewhere in Asia-Pacific, while a file is open. Never written to disk there |
| People, sharing, approvals | Singapore, with Supabase | The same |
| Backups, and the second copy of stored files | Singapore. The second copy is with another provider that has a region there | |
| Our own logs | Singapore. They hold IDs, times and error codes, and never content | |
| Cloudflare's logs | Where Cloudflare keeps them. They hold addresses and times, and no content. Our web addresses hold IDs only | |
| What a request or reply says on its way | Nowhere. It is encrypted | It is opened at the Cloudflare office nearest to the person |
| Text and numbers that an agent or the meaning search sends to a model | Singapore, if our agreement with OpenAI includes it. [OpenAI offers to store data there](https://developers.openai.com/api/docs/guides/data-residency) | Outside Singapore. The same page says that OpenAI does not process there. An organisation can switch this off |

Unit 5.2 checks each line against the live service before the first customer. A customer who needs everything in one country can run it themselves. If many ask, we run the same container with another company that has a Singapore region.

**Speed.** Each save makes one trip to the database. If the container is far from Singapore, that trip gets longer. Unit 5.2 measures it before anyone uses the service.

**Finding the right server.** On Cloudflare a container has no address of its own. It can be reached [only through a small object that belongs to it](https://developers.cloudflare.com/containers/concepts/architecture/). A request goes to a Worker. The Worker knows from a short list which server an organisation uses, and passes the request to the object with that name. It asks no database. The container then checks in the database whether it owns the file, or takes it over, so the database stays the only authority. With one steady server there is nothing more to choose. With several, the ID of the file decides which one. The Worker is one small file, and elsewhere the same name leads to an ordinary address. Whatever a container holds in memory or on disk can be lost at any time.

**Releasing to a few customers first.** Cloudflare can [update a share of the containers](https://developers.cloudflare.com/containers/configuration/rollouts/). With one container, that share is everybody. So there are two named servers from the first paying customer on: the steady one and the new one. A list says which organisations use the new one, starting with ours. The Worker and the container can also change at slightly different moments, so each version understands the one before.

Two names do not yet mean two versions. So each server tells the version it was built from, and every release asks both and compares. The test for a release has an old browser that is already connected, a new one that uses something new, a cell that someone is typing in, and a file that both have changed.

**Files and the database are backed up together.** Supabase's backups of the database [do not include stored files](https://supabase.com/docs/guides/platform/backups). A restored database could point at files that are gone. So:

- A stored file never changes. A new version is a new file, with a checksum in its name.
- It is uploaded and checked first, and only then does the database mention it.
- Nothing is removed while any backup we keep still mentions it.
- Every night new files are copied to a second place, with a list that says which database backup they belong to.
- Unit 5.2 restores both into an empty project and compares histories, attachments and sources.

**A restored service stays closed until it knows what has happened since.** A backup from last night still says that Ben works there. He left this morning. If we simply opened the doors, his access would be back. So the few things that must never come undone are also written to a second place, outside the database, where nothing can be changed or removed. They are rare, so the extra step costs little:

| Written there | After a restore |
| --- | --- |
| Someone left, or lost access to something | Applied again, before anyone can sign in |
| A file was deleted for good | Deleted again |
| An organisation has moved to its own server | It stays closed here |
| Something went out that cannot be called back, such as an email | It is not sent twice |

**It is written there first, and then in the database.** If the second step fails, the list holds something that never happened, and the check after a restore shows it to us. The other way round, something could have happened that the list does not know. Until both are written, the person is not told that it is done.

Signing out, disconnecting an agent and using an approval are not on this list either. They need no entry, because a restore ends every session, every connection and every approval, as the next rule says. Ordinary edits are not on it. An earlier version also kept every `changeId` there. That would have put a second store in the way of every letter that someone types, and a reviewer showed that it was not needed, because of the next rule.

**A restored service counts as a new generation.** The generation is a number that is part of every session, download link, page of a long reply, approval and revision that we hand out. After a restore it goes up, so everything that was handed out before is void, and people sign in and connect their agents again. An edit that comes with an old number is refused with "we went back to 02:00, please look again". So a repeated request is never quietly done a second time on top of older data.

**Before the doors open, a script proves that the list is complete.** Each entry has a number without gaps and the fingerprint of the one before, so a missing one in the middle shows. A missing one at the **end** does not: entries 1 to 100 look complete, also if there was a 101. So the number of the last entry is kept in a third place as well, with another account. The order is: the entry, then that number, then the database. The number only ever goes up, so two servers that write at the same moment cannot put it back. After a restore the two are compared:

| What we find | What it means |
| --- | --- |
| They agree | The list is complete |
| The list goes further than the number | A server stopped in between. The entry counts, and the report says so |
| The number goes further than the list | Something is missing at the end. The service stays closed until a person has decided |
| One of them cannot be read | The same: closed |

**Two more things are kept beside the list, and not in the database:** the number of the generation, so restoring the same backup twice gives two different ones, and the [list of what we have announced](contracts.md#what-blocks-a-release), so a restore never takes something away that customers already use.

A restore opens first for us alone. A script goes through the list, reports every difference and only then lets people in. Work done between the backup and the failure may be lost. Telling each person which of their files went back is not built yet, so whoever restores tells them the time of the backup. The database keeps its backups for as long as the stored files that they mention.

**Files leave only through our server.** The storage key can read every organisation's files, so only one part of the server has it. It checks the person's access at the moment of the download. A direct link to the storage [cannot be withdrawn](https://supabase.com/docs/guides/storage/serving/downloads), so we do not hand any out.

**How large a workbook can be.** About 3.1 million numbers can be changed on a server with 4 GB. More memory for the server and for the processes that read and write files raises that size. [Memory and large files](guide/run-it.md#memory-and-large-files) has the table.

**What it costs.** One mid-sized container with 6 GB of memory, always on, comes to about $45 a month at [Cloudflare's prices](https://developers.cloudflare.com/containers/pricing/), if its processor is busy a tenth of the time. Supabase, network traffic and AI use come on top. The second server for new releases can sleep when nobody uses it. When one steady server is not enough, we add another, and each file is open on one of them.

## Stage 3: run by the customer

- They get the container, the published packages, a file that starts everything with one command, and a licence key.
- **The licence works without contacting us.** The key is a signed file with an end date. The server looks at the date each time an edit is saved, and not only when it starts. So a server that runs for a year notices the end. It warns from 30 days before. We learn nothing about their use.
- **We trust the clock of their computer, within limits.** Whoever runs a server can set its clock, and we do not try to win that game. But an honest mistake must not lock anyone out or give a year away:
  - The server remembers the latest time it has seen, and stores it. If the clock goes back behind that, it uses the stored time and says so to the administrator.
  - A clock that jumps ahead by more than a day does not end a licence at once. The stored time follows only after the new time has held for a day, or after an administrator has confirmed it. If it was wrong, they can put it right with a new licence file. So a server that was switched off until long after its licence ended can be edited on for one last day. We accept that day, because the other choice is to lock out an honest customer whose clock jumped.
  - An edit counts as in time if the server had received and written it down before the end. Then it is finished, also if the saving takes longer or the server restarts in between.
- **When a licence ends, nothing is deleted and nobody is locked out.** Files can be opened and downloaded for as long as they keep the server, also if it was switched off for a year. Only editing stops. Taking away someone's access, deleting for good and exporting still work, because those keep people safe.
- They choose when to update. [Contracts](contracts.md) keep their integration working across versions.

## Trial, plans and payment

| Question | Proposal. Yours to decide |
| --- | --- |
| How long is a trial? | 14 days, without a payment card |
| What limits it? | 20 files, 3 people and a daily amount of agent work. Every feature is included, so people judge the whole product |
| What happens when it ends? | Files can still be opened and downloaded for 90 days, and not changed. Then they are deleted. We write twice before that, with a link to everything in one download |
| What if a paid plan ends? | The same on our service. On a customer's own server, [nothing is ever deleted](#stage-3-run-by-the-customer) |
| What about an edit at that moment? | An edit that the server had received and written down before the end is saved, as on a [customer's own server](#stage-3-run-by-the-customer). Everything else stays on the screen and in that browser, with a button to copy it. If the plan starts again, it can be sent |
| How do people pay? | On pages that a payment company hosts, such as Stripe. No card number reaches us |
| What does it cost? | Your decision, after the first people have tried it |

**Trials are a setting of our app, and off without it.** `OFFICE_TRIAL_FILE` names a file with the limits and the service that sends letters. A copy that needs a licence refuses to start with it, so a customer who runs the server themselves never has a sign-up page by accident.

```json
{
  "days": 14, "files": 20, "people": 3, "agentWork": 200, "requests": 600,
  "agentWorkOfAllTrials": 20000,
  "letters": { "address": "https://mail.example.com/emails", "from": "Agent Office <office@example.com>", "secret": "…" }
}
```

- `agentWork` is for one organisation and one day, `agentWorkOfAllTrials` for all trials together and one day, and `requests` for one minute. `null` means without a limit, except for `agentWorkOfAllTrials`.
- The server sends `{ "from", "to", "subject", "text" }` to the address, with the secret as a bearer token. `"letters": "print"` writes each letter to the terminal instead, to try it on this Mac: `OFFICE_TRIAL_FILE=trial.json bun run start`.
- **An account is made only after the person opens the link in the letter.** The link works once, for one day. So nobody can take the address of somebody else. The page says the same whether an address has an account or not, and only the letter tells. One address gets at most one letter in ten minutes.
- Not tried yet: a real service for letters. Not built yet: payment. Without a payment company, a trial that has ended can be read and downloaded, and nothing is deleted.

**Limits live in one place.** A plan is a short list of numbers. The refusal names the limit, and no feature knows which plan an organisation has. The count goes up in the same database transaction as the work itself. So when two people each make the 20th file at the same moment, one of them is refused.

**Payment messages can come late, twice or in the wrong order.** [Stripe says so itself](https://docs.stripe.com/webhooks). So a message is only a hint to look. It puts a job in the queue for that customer, and one job at a time asks the payment company for the plan as it is now, and stores that. One at a time matters: if two asked at once, the slower one could write down the older answer last. If a message came while a job was running, the job runs once more.

**Deleting an organisation takes three steps,** because somebody can pay at any moment, also in the second after we have looked:

1. The page for paying closes for this organisation, and we end what is still open at the payment company. Then we ask it once more. If it does not answer, nothing happens that day, and we try again on the next.
2. The organisation is locked away for 30 days. Nobody can open it, and nothing is gone. If a payment turns up after all, everything comes back.
3. After a last look at the payment company it is deleted for good.

**Agent work costs us money in a trial.** Each organisation has a daily limit, and so does the whole service. When the service reaches its own, trials wait until the next day and paying customers do not.

### What is built

- **Plans and limits.** The numbers of a plan stand in the table `plan`: files, people, agent work a day, requests. No number means no limit, and a server without plans has none. The daily amount of agent work starts anew at 00:00 UTC.
- **The end of a trial.** Read-only for 90 days, two letters in that time, then locked for 30 days, then deleted. The first day of the 30 is after the 90. If the payment company does not answer, nothing happens and the server asks again. The server sends no email itself: whoever starts it hands in a way to send the letters. Without one, nobody is locked out, because nobody could have been told.
- **The payment company is an interface with two questions:** what is this customer's plan now, and close what is open. No company is connected yet. The tests use a pretend one.
- **Deleting.** An administrator does it on the page `/organisation/delete` by typing the name. For 30 days every administrator can bring it back on the page for signing in, or where the app asks people to sign in.
- **In the app.** Administrators see the plan and what is used of it in Settings, at "This organisation", with the way to both pages. Everybody sees one line at the top when a plan has ended or a move was asked for, with the date and the names of administrators. While nothing can be changed, the app does not offer it. Who comes back to a closed organisation reads who closed it, when, and until when it can be brought back.

**What is left after deleting.** No row and no stored file holds the organisation any more. Two things stay. The list outside the database keeps its ID, the date and the word "deleted", and no name. And backups that were made before still hold everything until they are deleted themselves, at the latest after their normal time. If one of them is put back, the server reads the list when it starts, and deletes the organisation again before anybody gets in. So the list has to survive a restore: put the newest one back, and not the one from the backup.

### What is not built

- A connection to a real payment company, with the pages for paying and the address for its messages.
- Everything in one download. The letters link to the app, where files are downloaded one by one.
- A message to the other administrators when one of them deletes the organisation. They read it in the app, when they open it.

## Moving between the ways

- **From trial to paid:** nothing moves. The plan changes.
- **The old place closes before the new one opens.** First the hosted organisation becomes read-only, and the copy is checked. Then "closed" is written to the list outside the database, and only after that does the new server let people in. If anything stops in between, both stay closed for a moment, and never are both open. Otherwise Ben, who is removed on the new server, could still read the old one.
- **From hosted to self-hosted:** an administrator downloads one archive with every file, its history, folders, people and sharing, all as they were at one moment. Their own server reads it. People are matched to the customer's own sign-in, and nobody gets access until an administrator has approved the list.
- **Restricted files are locked in the archive,** each for itself. The key travels separately, from our server to theirs. So the archive alone opens nothing, and neither the archive nor the app shows such a file to an administrator. On the new server it opens only for the people who had access.
- **What we cannot promise.** Whoever runs the new server holds its keys, and someone who controls a server can reach what is on it. That is true of any software that a company runs itself. So the page that starts a move says it, every owner of a restricted file is told before, and can leave the file behind. An earlier version of this plan claimed that the administrator "cannot open" them. Both reviewers showed that this cannot be kept.
- **A restricted file gets a new owner only if none of its owners comes along.** An administrator names one. That is recorded, and the people who have access see it. It is the same rule as on our own service.
- **While the final copy is made, nobody can edit.** A first copy runs while people work. Then the service here becomes read-only, the rest is copied and compared, and only then does the new server open. From that moment nobody edits on the old one, so there are never two that both accept edits. If the comparison fails, the old one opens again.
- **When the new server has opened, the old one closes for everyone.** Sessions, API keys, connected agents and download links end there. Otherwise somebody who is removed on the new server could still read everything on the old one, which knows nothing of it. A locked copy stays for 30 days in case the move has to be undone. Only we and an administrator together can open it, and then it is deleted.
- **Files that were left behind on purpose** go to a place of their own, with the owner and the people they had. The owner is told, and it counts as their organisation from then on.
- **Keys are not taken along.** API keys, sessions and connected agents belong to one installation, and are made anew on the other.
- **Back again** works the same way.

### How a move goes

| Step | Where | What |
| --- | --- | --- |
| 1 | New server | `move code` shows the code of this server. It is a public key |
| 2 | Old server | An administrator puts the code in on the page `/organisation/move`, which Settings links to. From then on everybody sees a note that says when the move is, and that whoever runs the new server can reach everything. If there are restricted files, 7 days have to pass |
| 3 | Old server | `move out` closes the organisation for everybody, waits for what is being saved, and writes two files: the archive and its keys. The keys open only with the private key of the new server |
| 4 | New server | `move in` writes a list of the people. An administrator fills in with which address each one signs in here, or nobody. The second `move in` reads everything in one go, compares it with the archive, and shows a receipt. The organisation is still closed |
| 5 | Old server | `move finish` with the receipt writes "moved" to the list outside, closes the organisation for good, and only then shows the opening code |
| 6 | New server | `move open` with that code lets people in. Each one gets a link of their own, which works only for their address |

Until step 5, `move stay` opens the old side again, and `move forget` removes what the new one has read. Each step can be called again if a server stops in the middle. [Run it yourself](guide/run-it.md#move-an-organisation-here-or-away) has every command, one after the other.

**What comes along:** files with their whole history, folders, the bin, workspaces, people, teams, sharing, drafts and reviews, source files. **What does not:** keys, sessions, connected agents, open invitations, approvals that wait, links for uploads and downloads, the plan, and jobs.

### What is simpler than planned

- **Nobody can open anything while the copy is made,** not even to read. There is no first copy while people work, so a large organisation is closed for longer.
- **A restricted file that should not go has to be in the bin before the copy.** It then stays behind and is deleted with the old copy. A place of its own for files left behind is not built.
- **A restricted file in the bin does not come along,** because nobody could decide about it there.
- **Both servers need the same version.**
- **Someone who already belongs to another organisation on the new server** cannot use their link. Give them another address in the list.
- **The locked copy on the old server cannot be opened again.** It is deleted after 30 days. Moving back to that server works only after that.
- **Letters to the owners of restricted files.** They see the note in the app, like everybody.

## What has to be true before strangers use it

| Check | Unit |
| --- | --- |
| A restricted file cannot be found by any route | 4.5 |
| One organisation can never reach another's files | 1.5 and 5.1 |
| Database and stored files have been restored together, and the result compared | 5.2 |
| A bad release goes back by itself, after real edits were made with it | 5.2 |
| An email reaches someone outside our own team | 5.2 |
| Someone who leaves can take everything with them, and have it deleted | 5.3 |
| You have written the terms and the privacy notice, or had them written | 5.3 |
