# Microsoft Teams for Nodstep

A [Nodstep](https://github.com/nodstep/nodstep) chat channel package that
lets people use Nodstep from Microsoft Teams. They chat with the Nodstep bot
one to one to start a job, as they would by email, answer questions from the
AI, and approve or reject with buttons. Notices that would otherwise go by
email go to Teams for everyone who has linked their account.

> **Status: 0.1.0, not yet tested against a live Microsoft 365 tenant.**
> It is checked by its tests and by Nodstep's own package loader, but nobody
> has run it with a real Teams bot yet. Try it on a test installation first,
> and please [open an issue](https://github.com/nodstep/channel-msteams/issues)
> with what you find. Version 1.0.0 will follow a live test.

## Contents

- [What it does](#what-it-does)
- [What you need](#what-you-need)
- [Adding it to Nodstep](#adding-it-to-nodstep)
- [Adding it without Docker](#adding-it-without-docker)
- [Connecting Teams](#connecting-teams)
- [Updating](#updating)
- [Taking it out](#taking-it-out)
- [How it differs from Slack](#how-it-differs-from-slack)
- [Security](#security)
- [Developing](#developing)

## What it does

- People find the **Nodstep** app in Teams and chat with it one to one. The
  first time someone writes, the bot answers with a link to Nodstep; once
  they open it signed in, their Teams account is linked to their Nodstep
  user, if Teams gives the same email address.
- A new message is a new request. Nodstep answers in the same chat.
- Approvals arrive with **Approve** and **Reject** buttons when they can be
  decided outside Nodstep. Once pressed, the buttons are replaced by the
  outcome.
- The bot reads only its one-to-one chats. It cannot read teams, channels,
  group chats or anyone's other messages.

## What you need

- Nodstep **0.8.1 or later**, run with Docker Compose or
  [without Docker](#adding-it-without-docker).
- A **public `https` address** for Nodstep (its `APP_URL`): Microsoft
  delivers messages to it over the internet.
- A **Microsoft 365** tenant with Teams, and someone who can approve apps in
  the **Teams admin center**.
- An **Azure subscription** to create the Azure Bot. The bot's free pricing
  tier is enough, and the Teams channel is free.

## Adding it to Nodstep

A channel package is server code that runs inside Nodstep with its full
rights, so Nodstep loads packages only at start-up, and only from a folder
that its own user cannot change. With Docker, that folder is in Nodstep's
image: you build an image that is Nodstep's own with this package added, and
run Nodstep from it. (Without Docker, see
[Adding it without Docker](#adding-it-without-docker).) All commands run on
the server, in the folder that holds Nodstep's `docker-compose.yml` (below,
`/opt/nodstep`).

**1. Get this package**, at the version you want, next to Nodstep:

```sh
git clone --branch v0.1.0 https://github.com/nodstep/channel-msteams.git /opt/channel-msteams
```

**2. Tell Docker Compose to use the image with Teams in it.** Copy the
example override file next to Nodstep's `docker-compose.yml`:

```sh
cp /opt/channel-msteams/docker-compose.override.example.yml /opt/nodstep/docker-compose.override.yml
```

It makes Nodstep's `app` and `worker` run from an image named
`nodstep-msteams`. (If you already have a `docker-compose.override.yml`,
add its `image:` and `build:` lines to yours instead.)

**3. Build Nodstep's image, then the image with Teams on top, and start:**

```sh
cd /opt/nodstep
docker compose -f docker-compose.yml build app
docker build -t nodstep-msteams --build-arg BASE=nodstep /opt/channel-msteams
docker compose up -d
```

The first command builds Nodstep as usual (it names its image `nodstep`).
`-f docker-compose.yml` leaves the override out for that one command, as the
override stops Compose from building Nodstep itself. The second adds this
package to it, owned by root as Nodstep requires.

**4. Check that Nodstep loaded it.** Its log says so at start-up, with the
SHA-256 of the package's code:

```sh
docker compose logs app | grep -i msteams
```

Under **Admin → Settings → Chat**, Microsoft Teams is now listed, with the
same SHA-256. It should match the `channel.js.sha256` attached to this
package's [release](https://github.com/nodstep/channel-msteams/releases) of
that version. If the package was skipped, that page and the log say why.

## Adding it without Docker

If Nodstep runs as two Node.js processes, as in Nodstep's
[Install without Docker](https://github.com/nodstep/nodstep/blob/main/docs/technical-guide.md#install-without-docker),
there is no image to build: Nodstep loads packages from the folder named by
its `CHANNELS_DIR` setting. The commands below use that guide's layout
(Nodstep in `/opt/nodstep`, run by the user `nodstep` as the systemd services
`nodstep` and `nodstep-worker`); adjust them to your server.

**1. Download the release and check it.** It holds the package already
built, so neither Node.js tools nor a build are needed:

```sh
mkdir -p ~/msteams-0.1.0 && cd ~/msteams-0.1.0
curl -fLO https://github.com/nodstep/channel-msteams/releases/download/v0.1.0/channel-msteams-0.1.0.tgz
curl -fLO https://github.com/nodstep/channel-msteams/releases/download/v0.1.0/channel.js.sha256
tar xzf channel-msteams-0.1.0.tgz
(cd msteams && sha256sum -c ../channel.js.sha256)
```

The last command should print `channel.js: OK`.

**2. Put it in a folder that belongs to root.** Nodstep skips a package
that its own user could change, so the folder must not be inside
`/opt/nodstep`, which that user owns:

```sh
sudo mkdir -p /opt/nodstep-channels
sudo cp -r msteams /opt/nodstep-channels/
sudo chown -R root:root /opt/nodstep-channels
sudo chmod -R go-w /opt/nodstep-channels
```

That gives `/opt/nodstep-channels/msteams/channel.json` and `channel.js`.

**3. Tell Nodstep where it is.** Add this line to `/opt/nodstep/.env`, which
both the server and the worker read:

```sh
CHANNELS_DIR=/opt/nodstep-channels
```

**4. Restart both**, as a package is loaded only at start-up, and check
that they loaded it:

```sh
sudo systemctl restart nodstep nodstep-worker
sudo journalctl -u nodstep -u nodstep-worker --since "5 min ago" | grep "Chat channel package"
```

Both should say `msteams 0.1.0 (built for Nodstep 0.8.1)` with the SHA-256
from `channel.js.sha256`. **Admin → Settings → Chat** shows the same, or why
the package was skipped (for example, a file that does not belong to root).

Nodstep still needs a public `https` address, as Microsoft must reach it.

## Connecting Teams

The settings page in Nodstep walks through these steps, with the addresses
to copy. In short:

1. **Create the bot.** In the [Azure portal](https://portal.azure.com),
   create an **Azure Bot**. Under *Microsoft App ID*, choose **Single
   Tenant** and **Create new Microsoft App ID**.
2. **Point it at Nodstep.** In the bot, open **Configuration** and set the
   **Messaging endpoint** to
   `https://<your Nodstep address>/api/channels/msteams/hooks/messages`.
3. **Copy its IDs and a secret.** From the same page, copy the **Microsoft
   App ID** and the **App Tenant ID** into Nodstep. Choose **Manage
   Password**, add a **New client secret**, and copy its **Value** (not its
   Secret ID) into Nodstep.
4. **Add Teams.** In the bot, open **Channels** and add **Microsoft Teams**.
5. **Save in Nodstep**, under **Admin → Settings → Chat**. Nodstep asks
   Microsoft to sign the bot in, and saves only if that works. Only one chat
   app is used at a time: if Slack is connected, disconnect it first.
6. **Publish the app in Teams.** In the
   [Teams Developer Portal](https://dev.teams.microsoft.com), choose
   **Apps → New app**. Fill in the basic information, then under **App
   features** add a **Bot**: choose *Enter a bot ID*, give the Microsoft App
   ID, and tick only the **Personal** scope. Then **Publish → Publish to your
   org**. A Teams admin approves it in the
   [Teams admin center](https://admin.teams.microsoft.com) under **Teams apps
   → Manage apps**. To have it show up for everyone without searching, pin it
   with an app setup policy.
7. **Try it.** In Teams, open the app and write to it. Follow the link it
   sends to link your account, then send a request.

**Client secrets expire** on the date chosen when they were added (at most
two years). Before then, add a new one under *Manage Password* and save it
in Nodstep, or the bot stops answering.

**Email addresses.** An account is linked to the Nodstep user with the email
address Microsoft 365 holds for it, which only your admins can set. Accounts
without one, and **guest** accounts, cannot be linked; they still get
everything by email.

## Updating

When you update Nodstep or this package, rebuild both images and restart.
Plain `docker compose up --build` is no longer enough, as the override makes
Compose use the `nodstep-msteams` image without building it:

```sh
cd /opt/channel-msteams && git fetch --tags && git checkout v<new version>   # only when updating the package
cd /opt/nodstep
docker compose -f docker-compose.yml build app
docker build -t nodstep-msteams --build-arg BASE=nodstep /opt/channel-msteams
docker compose up -d
```

Without Docker, download and check the new release as in
[Adding it without Docker](#adding-it-without-docker), replace
`/opt/nodstep-channels/msteams` with its `msteams` folder (owned by root),
and restart both services. Updating Nodstep itself is as its own guide says.

Each release of this package says which Nodstep version it was built for
(`nodstep` in `channel.json`). Nodstep loads it if that version is not newer
than its own, and not older than the oldest version whose channels it still
works with; Nodstep's changelog says when that changes.

## Taking it out

Remove `docker-compose.override.yml` from Nodstep's folder and run
`docker compose up -d --build`. Nodstep keeps the Teams settings and
people's links, so it all works again if you put it back. Until then,
people are told by email, and **Admin → Settings → Chat** offers to remove
the Teams settings, which lets another chat app be connected.

Without Docker, delete `/opt/nodstep-channels/msteams` and restart both
services.

## How it differs from Slack

- **No threads.** A one-to-one chat in Teams has no threads. When the bot
  asks about a request or a job, people answer with Teams' **Reply** on the
  bot's message (hover over it, then *Reply*), so the answer reaches that
  request or job. A message written on its own is a new request, except
  right after the bot asked a question about the last one.
- **No files.** A bot can send a file in Teams only after the person accepts
  it, so messages that carry files (from the *Tell people* action) go by
  email instead.

## Security

Every delivery to the messaging endpoint must carry a token signed by the
Microsoft Bot Framework with a key endorsed for Teams, issued for this
bot's App ID, still valid, and naming the same reply address as the
delivery. It must then come from the connected Microsoft 365 tenant.
Anything else is refused with 401 and recorded in Nodstep's audit log.

The bot's own token is sent only to Microsoft's addresses for Teams, never
to an address named in a delivery.

Like every chat channel package, this one runs inside Nodstep with its full
rights. Read its code, or trust its authors as you trust Nodstep's own.
Report security problems as [Nodstep's security policy](https://github.com/nodstep/nodstep/security/policy)
says.

## Developing

```sh
npm install
npm run typecheck
npm test
npm run build      # dist/channel.js
```

The interface it implements is `@nodstep/channel-sdk`, installed from the
Nodstep release it is built for (see `package.json`). How chat channels work
is in Nodstep's [Writing a chat channel](https://github.com/nodstep/nodstep/blob/main/docs/writing-a-chat-channel.md).

To try it against a Nodstep run from source, see that guide's *Trying it
out*: copy `channel.json` and `dist/channel.js` into a root-owned folder
named `msteams`, and point `CHANNELS_DIR` at its parent. Microsoft must reach
your computer, so use a tunnel with an `https` address as Nodstep's
`APP_URL`.

A release is made by pushing a tag `v<version>` matching `package.json`,
`channel.json` and `src/version.ts`. The release workflow attaches
`channel-msteams-<version>.tgz` (the package folder, ready to copy into a
channels directory) and `channel.js.sha256`.

## License

Apache License 2.0. See [LICENSE](LICENSE).
