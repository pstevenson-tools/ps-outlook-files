# ps-outlook-files

**Opens the two files only Outlook likes, `winmail.dat` and `.msg`**, right in the browser. You get the message, the people and every attachment, and you can turn it into an `.eml` that nearly every mail app reads.

**▶ [Use it live in your browser](https://app.p-stevenson.com/dev-tools/outlook-msg-opener/)** on app.p-stevenson.com. No sign-up, and nothing to install.

[Download](https://app.p-stevenson.com/dev-tools/outlook-msg-opener/#download) · [Examples](examples) · [Functions](#functions)

[![The Outlook message opener on my website, ready for a file](screenshots/tool.jpg)](https://app.p-stevenson.com/dev-tools/outlook-msg-opener/)

*The [free tool on my site](https://app.p-stevenson.com/dev-tools/outlook-msg-opener/) is built on this file. No sign-up.*

- **Mail, meetings, contacts, tasks and notes**
- **Every attachment**, and emails attached to emails, as deep as they go
- **The words come through** even when they were only saved as Outlook's packed rich text
- **Writes `.eml`**, with the pictures and attachments inside
- **Nothing is uploaded**, and nobody needs Outlook
- One file, 19 KB (8.6 KB gzipped), with nothing else to install and types for TypeScript

## Contents
[Quick start](#quick-start) · [Examples](#examples) · [Functions](#functions) · [Before you show the message](#before-you-show-the-message) · [Questions](#questions) · [Browsers and testing](#browsers-and-testing) · [More like this](#more-like-this) · [License](#license)

## Quick start

```html
<label>Pick a winmail.dat or .msg <input type="file" id="file" accept=".dat,.msg"></label>
<script src="https://cdn.jsdelivr.net/gh/pstevenson-tools/ps-outlook-files@1.0.0/dist/ps-outlook-files.min.js" integrity="sha384-a+dH+gMRAfDBFGyAw06SS7XJG9xftdJuxVVDSjsitiAg1HZHhvfx5Ar04umUXXYe" crossorigin="anonymous"></script>
<script>
document.querySelector('#file').onchange = async (e) => {
  const data = new Uint8Array(await e.target.files[0].arrayBuffer());
  const isWinmail = data[0] === 0x78 && data[1] === 0x9f;
  const mail = isWinmail ? PSOutlook.readWinmail(data) : PSOutlook.readMsg(data);

  console.log('Subject: ' + mail.subject);
  console.log('From: ' + mail.from.name + ' ' + mail.from.email);
  for (const f of mail.files) console.log('Attached: ' + f.name + ' (' + f.data.length + ' bytes)');
};
</script>
```

![A winmail.dat file opened on a page, with its subject and one attachment called menu.pdf](screenshots/open.jpg)

There's a small made-up `winmail.dat` in [`examples/files`](examples/files) to try it with.

**Rather keep the file on your own site?** Take `ps-outlook-files.min.js` from [`dist`](dist) and point the script tag at it.

| File in `dist` | For |
|---|---|
| `ps-outlook-files.min.js` | A normal script tag. Adds one global, `PSOutlook` |
| `ps-outlook-files.js` | The same thing, readable. Works with `require`, too |
| `ps-outlook-files.mjs` | `import { readMsg } from './ps-outlook-files.mjs'` |
| `ps-outlook-files.d.ts` | Types for TypeScript |

To see the examples run, use `npx serve` in this folder and open `/examples/`.

## Examples

### Let people save an attachment
`data` is a plain array of bytes, so it goes straight into a `Blob`.

```js
for (const f of mail.files.filter((f) => !f.hidden)) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([f.data], { type: f.type }));
  a.download = f.name;
  a.textContent = 'Save ' + f.name;
  document.body.append(a);
}
```

### Turn a .msg into an .eml

```js
const eml = PSOutlook.toEml({
  subject: 'Spring menu',
  from: { name: 'Dana Whitlock', email: 'dana@example.com' },
  to: [{ name: 'Sam', email: 'sam@example.org' }],
  date: new Date('2026-04-14T13:15:00Z'),
  text: 'Here it is. The soup is new.',
});

console.log(eml.split('\r\n').filter((l) => /^(Subject|From|To|Date):/.test(l)).join('\n'));
```

It prints:

```text
From: "Dana Whitlock" <dana@example.com>
To: "Sam" <sam@example.org>
Subject: Spring menu
Date: Tue, 14 Apr 2026 13:15:00 +0000
```

What `readMsg()` gives back goes straight in, too: `PSOutlook.toEml(mail)`. Add `{ draft: true }` and Outlook opens it ready to send.

## Functions
| Function | What it does |
|---|---|
| `readMsg(data)` | Reads an Outlook `.msg` file |
| `readWinmail(data)` | Reads a `winmail.dat` file |
| `toEml(mail, { draft })` | Writes an email any mail app can open |
| `unpackRtf(data)` | Unpacks Outlook's squeezed rich text |
| `readRtf(data)` | Turns rich text into `{ html, text }` |

`data` can be an `ArrayBuffer` or a `Uint8Array`. A file that isn't what it says it is throws an error with a readable message.

### What you get back
| Name | What's in it |
|---|---|
| `kind` | `mail`, `meeting`, `contact`, `note`, `task` or `list` |
| `subject` `from` `to` `cc` `bcc` `date` | People are `{ name, email }` |
| `html` `text` `rtf` | The message, in each way it was kept |
| `files` | Attachments: `name`, `type`, `data`, `cid` for pictures in the message, `hidden`, and `message` when it's an email |
| `event` `contact` | The meeting's times and place, or the contact's phones and emails |
| `headers` `id` `replyTo` `references` | The original headers, when Outlook kept them |
| `draft` | It was never sent |
| `notes` | Anything that couldn't be read, in simple terms |

## Before you show the message
**The HTML comes from a stranger.** Don't put it straight on your page. Show it in an `<iframe sandbox>`, and use a Content Security Policy in there that blocks scripts and pictures from the web, because marketing emails carry tiny pictures that tell the sender when you looked.

## Questions

### Does it open .pst files?
No. In classic Outlook, select the emails and drag them into a folder. Each one becomes a `.msg`.

### Why is an attachment missing?
Sometimes it was only ever a link to a shared file. When that's so, it's in `notes`.

### Are the .eml copies exact?
The words, people, dates and files come along. Things only Outlook has, like categories and flags, stay behind. Keep the original if it may matter in a dispute.

## Browsers and testing
Made for current versions of Chrome, Edge, Firefox and Safari.

- **Tested in:** Chrome on Windows. Every example here ran in a real browser before it was written down.
- **Not tested on:** a real iPhone or Mac. If something's off, [open an issue](https://github.com/pstevenson-tools/ps-outlook-files/issues).

## Help and changes
Found a mistake? [Open an issue](https://github.com/pstevenson-tools/ps-outlook-files/issues), with an example that shows it if you can. I answer when I'm able to.

These files are built from the source of my website, so I carry fixes over by hand instead of merging them here.

## More like this
- [Outlook message opener](https://app.p-stevenson.com/dev-tools/outlook-msg-opener/): use it on a page, with no code
- [winmail.dat opener](https://app.p-stevenson.com/dev-tools/winmail-opener/)
- [Search for a pile of old emails and documents](https://app.p-stevenson.com/services/ai/search-your-documents/)
- [All the free developer tools](https://app.p-stevenson.com/dev-tools/) and [free courses](https://app.p-stevenson.com/courses/)

## License
[MIT](LICENSE). **Free for any project, paid client work included.** Keep the comment at the top of the file. That's my credit, and you don't have to show it on your page.

Made by [Peter Stevenson](https://app.p-stevenson.com/).
