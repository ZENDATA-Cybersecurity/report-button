# ZENDATA Report

The button "Report this email" ("Signaler ce courriel") for Outlook. It sends a suspicious email to ZENDATA, unchanged, as one attachment.

The source is public so that every customer can check what runs in their Outlook.

## What it does

| Where | What the person sees | How the report leaves |
| --- | --- | --- |
| Microsoft 365: web, Windows, Mac | The button in Outlook's own place for reports, a small window, a thank you. The email moves to Deleted Items | Microsoft Graph, from the person's mailbox |
| Microsoft 365: iPhone, Android | The button in the menu of the message, a small panel | The same |
| Exchange Server | The button in the ribbon, the same panel | The Exchange server itself |

The report goes to one address, `support@zendata.security`. It holds the original email (`original.eml`, byte for byte), the person's comment, and whether the person clicked a link, opened a file or replied. An email of more than about 3 MB is forwarded by Exchange instead, without the `.eml` file, and the report says so.

## What it may do

| Right | Why |
| --- | --- |
| `Mail.Send` (Microsoft Graph, as the signed-in person) | Send the report |
| `Mail.Read` (Microsoft Graph, as the signed-in person) | Phones only: Outlook on a phone does not hand over the original |
| `ReadItem` (Outlook, Microsoft 365) | Read the opened email |
| `ReadWriteMailbox` (Outlook, Exchange Server) | Exchange lets an add-in send only with this level |

It never asks for the right to change or delete mail in Microsoft 365. The sign-in token stays in memory. There is no server of ours, no counter, no cookie.

## Check it yourself

```
npm ci --ignore-scripts
npm run check          # types, build, tests
npm run compare-live   # is the published button exactly this source?
```

`dist/report-button/release.json` lists the SHA-256 of every published file.

## Change it

1. A branch and a pull request. The checks must be green, and a second person approves.
2. After the merge GitHub builds and publishes by itself, once the second person approves the release as well. Nothing is ever published from a computer.
3. New code reaches everybody within minutes. A change of `manifests/` (words of Outlook's window, name, pictures, rights) reaches a customer only when their administrator installs the new file: raise `manifestVersion` in `config.json` and plan it.

The address `https://zendata-cybersecurity.github.io/report-button/` can never change: it is written in every installed button and in the sign-in. That is why this repository is called `zendata-cybersecurity.github.io`, and why nothing else is published here.

| Folder | Content |
| --- | --- |
| `src/report.js` | What a report looks like |
| `src/event.js` | The button on a computer |
| `src/panel.js` | The panel on phones and Exchange Server |
| `src/graph.js`, `src/exchange.js` | Sending through Microsoft 365 and Exchange Server |
| `src/texts.js`, `manifests/` | Every word, English and French |
| `tools/build.mjs` | Makes `dist/`, what GitHub publishes |

## Security

See [SECURITY.md](SECURITY.md).
