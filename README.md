# oc-m365

Microsoft 365 for OpenCode agents: Outlook mail and calendar, Teams chats and
channels, OneDrive and SharePoint files, and people — through Microsoft Graph,
as the signed-in user. Anything other people see (sending mail, replies, meeting
invitations, Teams messages, sharing links) asks first by default, and the
built-in `m365` skill teaches agents to draft first and keep requests small.
macOS and Linux; the current OpenCode (2.6.7) and Pixi.

## Sign-in

A Microsoft sign-in as the user (SSO, MFA, Conditional Access): in the browser on
the OpenCode computer, or with a code on any device. The plugin keeps and
refreshes its own tokens (encrypted; never shown to agents).

It signs in with Microsoft's own **Microsoft Graph Command Line Tools** app
(`14d82eec-204b-4c2f-b7e8-296a70dab67e`, the app Graph PowerShell uses), or with
an app registration from your IT (`clientId`).

**Many organizations require an administrator to approve** mail, Teams and file
access ("Approval required" during sign-in). The GUI and the agent show a ready
request for IT naming the app and the delegated permissions. Access presets:

| Preset | Permissions (delegated) |
|---|---|
| `full` (default) | User.Read, Mail.ReadWrite, Mail.Send, Calendars.ReadWrite, Chat.ReadWrite, ChannelMessage.Send, Team.ReadBasic.All, Channel.ReadBasic.All, Files.ReadWrite.All, Sites.ReadWrite.All, People.Read |
| `read` | User.Read, Mail.Read, Calendars.Read, Chat.Read, Team.ReadBasic.All, Channel.ReadBasic.All, Files.Read.All, Sites.Read.All, People.Read |
| `custom` | your list |

## What agents get

| Tool | |
|---|---|
| `m365_list` | Accounts, who is signed in, unread mail, granted permissions, what the agent may do |
| `m365_graph` | Any Microsoft Graph request (v1.0 or beta), including `$batch` |
| `m365_download` / `m365_upload` | Files to and from OneDrive/SharePoint (any size), mail attachments |
| `m365_account_upsert` / `_remove`, `m365_signin`, `m365_refresh` | Setup |

## Permissions

Per account, for mail, calendar, Teams & chat, OneDrive & SharePoint, people &
directory and other: read, change, **send / share (others see it)**, delete,
admin; plus edit/remove account. Each request is classified by method and path
(every request in a `$batch`). Defaults: reading and changing your own things
run; sending and sharing, deletes, admin and unknown writes ask. Editable in the Microsoft 365 tab of **Settings ›
Accounts** in the Desktop app, or with `/m365` in the terminal;
**Allow always** on a prompt writes allow.

## In the terminal

The OpenCode TUI has the same view: type `/m365` (or pick it in the command palette,
Ctrl-P). It shows your accounts, sign-in in the browser or with a code, tenant and access, the request for IT when approval is required, permissions, and export and import. Secrets are typed into a masked field and go straight to the plugin,
as in the desktop app; the agent only learns that they are set.

## Install

Requires the current [OpenCode](https://opencode.ai) (2.6.7; CLI or Desktop) and [Pixi](https://pixi.sh); macOS or Linux.

```sh
pixi exec git clone https://github.com/p-w-rs/oc-m365.git && cd oc-m365   # git from conda-forge
pixi run --locked install          # runs the tests, then installs a verified snapshot into your OpenCode config
```

OpenCode picks up the change by itself (or use `/reload`).
Then open **Settings › Accounts › Microsoft 365** (or `/m365`
in a session) and add an account, or from a terminal: `pixi run signin work --tenant company.com --email
you@company.com`.
Agents can also set things up for you when you ask.

```sh
pixi run --locked install-status   # what is installed, and whether its files are intact
pixi run --locked rollback         # back to the previous snapshot
pixi run --locked uninstall        # removes only this plugin's entry; your data stays
```

Updating: `pixi exec git pull && pixi run --locked install`. Accounts, sign-ins and permissions live in
`~/.local/share/oc-m365` and survive updates; move them between computers with **Export** / **Import** in the view.

## Development

```sh
pixi run --locked test            # fake Microsoft identity platform + Graph
pixi run --locked smoke-host      # real OpenCode CLI (pinned in the script), scripted model, fake Microsoft
```
