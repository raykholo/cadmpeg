# Deploying the portal

The portal is one binary, one SQLite file and a folder of uploads. It reads the booklet
(`../recipes.html`), its PDFs and `../expect.json` from the repo checkout next to it, so the
server runs from a checkout of this repo.

## What the box needs

- Debian 12 (or a Proxmox VM with it), on the tailnet, with Caddy in front.
- `apt install bubblewrap build-essential pkg-config curl git rsync`, and Rust from rustup
  (`curl https://sh.rustup.rs -sSf | sh`).
- Unprivileged user namespaces for bubblewrap (the default on Debian 12). Check with
  `bwrap --ro-bind / / true`; it must print nothing.
- The decoders the automatic check runs, built on the box from their repos (a binary built on a
  newer distro may not start on Debian 12):
  - `cadmpeg`: `cargo build --release`, then copy `target/release/cadmpeg` to
    `/opt/fixture-portal/bin/cadmpeg`.
  - `solidcraft-cli`: from the SolidCraft repo, `cargo build --release -p solidcraft-cli`, then copy
    it to `/opt/fixture-portal/bin/solidcraft-cli`.

  Without them the site still runs, but every upload reads "couldn't open"; the service log and the
  admin page say which one is missing.

## Layout

| Path | What |
|---|---|
| `/opt/fixture-portal` | This repo, checked out (booklet, PDFs, `expect.json`, `portal/`) |
| `/opt/fixture-portal/bin/` | `cadmpeg`, `solidcraft-cli` |
| `/var/lib/fixture-portal` | `FH_DATA`: `portal.db`, `uploads/`, `shots/` (owned by user `fixtures`) |
| `/etc/fixture-portal.env` | Settings, from `deploy/fixture-portal.env.example` |
| `fixture-portal.service` | systemd unit, from `deploy/fixture-portal.service`; listens on 127.0.0.1:8787 |

Stored files are recorded relative to `FH_DATA`, so the data folder can move as it is.

## Install

```sh
sudo git clone https://git.tail2663b7.ts.net/SolidCraft/cad-fixture-recipes.git /opt/fixture-portal
cd /opt/fixture-portal/portal && cargo build --release
sudo deploy/install.sh                      # fresh, empty data
sudo deploy/install.sh --data /tmp/fx-move  # or: bring in a backup (see "Move")
```

`install.sh` creates the `fixtures` user and the data folder, writes `/etc/fixture-portal.env` from
the example if it isn't there, installs and starts the service, and prints `status`. Then set
`FH_BASE_URL` (public name, used in volunteer links) and `FH_ADMIN_BASE_URL` (tailnet name, used in
admin links) in the env file and `sudo systemctl restart fixture-portal`.

## Caddy

`deploy/Caddyfile.example`: the public name passes only `/v/*` (volunteer pages) and
`/booklet.pdf`, and answers 404 to everything else, so `/admin/` is reachable only on the tailnet
name. The request body limit is 60 MB (uploads are capped at 50 MB in the portal).

## Move from another box

On the old box (safe while it runs):

```sh
fixture-portal backup /tmp/fx-move      # the database and every uploaded file
rsync -a /tmp/fx-move newbox:/tmp/
```

On the new box, after the build: `sudo deploy/install.sh --data /tmp/fx-move`. Volunteer and admin
links keep working (they're tokens in the database); only the host name in them changes, so print
fresh ones with `fixture-portal invite HANDLE` (shows the existing link) and `admin-url`.

Stop the old site once the new one answers, so nobody uploads to both.

## Update

```sh
cd /opt/fixture-portal && sudo -u <owner> git pull
cd portal && cargo build --release && sudo systemctl restart fixture-portal
```

A booklet-only change (new `recipes.html` and PDF) needs no restart: the site reloads the booklet
when the file changes, and `/booklet.pdf` serves the newest PDF.

## Backup

`fixture-portal backup DIR` writes a consistent copy into an empty folder while the site runs. A
nightly timer, as user `fixtures`:

```sh
FH_DATA=/var/lib/fixture-portal /opt/fixture-portal/portal/target/release/fixture-portal \
  backup /var/backups/fixture-portal/$(date +%F)
```

Copy those folders off the box with the machine's usual backup (restic or similar). Volunteer files
are private unless the volunteer chose CC0; keep backups on our own machines.

## Commands on the box

Run them as `fixtures` with the env file loaded:

```sh
sudo -u fixtures bash -c 'set -a; . /etc/fixture-portal.env; cd /opt/fixture-portal/portal; ./target/release/fixture-portal status'
```

`status`, `invite HANDLE`, `relink HANDLE`, `admin-url`, `redo …`, `import …`, `delete-upload ID`,
`backup DIR`; `fixture-portal` with no command lists them.
