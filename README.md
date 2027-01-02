# Mailbench

A desktop email client for Kerio Connect mail servers, built with Python and Qt.

## Features

- **Multi-account support** - Connect to multiple Kerio Connect servers
- **3-pane layout** - Folders, message list, and preview pane
- **Compose, Reply, Forward** - Full email composition with HTML support
- **Drafts** - Saved to the server while writing; double-click one in Drafts to continue
- **Desktop popups** - For new mail in the inbox or all folders (off until turned on in Settings)
- **WebEngine-based editor** - Rich HTML compose with inline image support
- **Spell check** - Underlines misspelled words while writing (US English), all on your own computer
- **Attachments** - View, download, and attach files, or save all of them at once
- **Printing** - Print emails or save them as PDF files
- **Undo** - Take back deleted and moved messages, and sending for a few seconds
- **Address book integration** - Autocomplete from Kerio contacts and cached addresses
- **Calendar** - Month, week, day and agenda views with repeating events and guests
- **Tasks** - Due dates, priorities, progress and reminders
- **Notes** - Colored notes with search
- **Search** - Combine sender, recipient, subject, date and other filters as tags, and save them as favorites
- **Folders** - Create, rename and delete mail folders, and drag messages between them
- **Block sender/domain** - Drag messages to block folders
- **Message flagging** - Flag important messages
- **Keyboard shortcuts** - Efficient navigation and actions
- **AI summaries** - Let Claude or another assistant search and summarize your email and draft replies, without being able to send or change anything
- **Zoom support** - Ctrl+scroll or shortcuts to adjust preview size

## Security Features

- **Remote image blocking** - Prevents email tracking pixels
- **External link warnings** - Shows domain before opening links
- **Phishing detection** - Warns about homograph/lookalike domains
- **Dangerous attachment warnings** - Alerts for executable files and web pages
- **HTML sanitization** - XSS protection for message display
- **Secure credential storage** - Uses system keyring for passwords

## Requirements

- Python 3.10+
- Kerio Connect mail server with JSON-RPC API access

## Installation

```bash
# Clone the repository
git clone https://github.com/jpsteil/mailbench.git
cd mailbench

# Create virtual environment
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate

# Install dependencies
pip install -e .
```

## Usage

```bash
mailbench
```

On first run, go to **Accounts > Add Account** to configure your Kerio Connect server.

On Linux, Mailbench asks to be the default mail app, so email links open in it. **Settings > Default mail app** or `mailbench --set-default` does the same.

To email files, right-click them and choose:

- **Linux** - *Email...*, once Mailbench is the default mail app
- **Windows** - *Send to > Mailbench*, after **Settings > App launcher > Install**
- **macOS** - *Quick Actions > Email with Mailbench*, after **Settings > App launcher > Install**

Or run `mailbench report.pdf photo.jpg`.

### Summaries by an AI assistant

Mailbench has an MCP server, which lets an assistant like Claude work with your email while Mailbench is open: "Summarize my unread emails", "What did we agree with Ann about the move?", or "Draft a reply to Bob". It uses the accounts set up in Mailbench, and can:

- find emails by date, people, folder, or any words in them, including sent ones
- read emails, whole conversations, and attachments (PDF, Word, Excel, PowerPoint, text and pictures)
- save a reply in your Drafts folder, for you to check and send

It can't send, delete, move or mark anything, and emails stay unread.

For searching, it keeps a copy of your emails in `mail.db`, next to Mailbench's own database (`~/.local/share/mailbench` on Linux). Large mailboxes take a few requests until all of it is there. The file isn't encrypted, so use it on a computer with an encrypted disk. You can delete it at any time, and it's made again when needed.

**The emails it reads are sent to the company behind the assistant.** Check that this is allowed before using it for company email. Anyone can send you an email with instructions for an assistant in it, so be careful with assistants that can also do things for you without asking.

It's off until you turn it on, and needs Python 3.11 or newer:

1. In **File > Settings > AI assistants**, turn on the access.
2. Click **Copy Setup Command**, and save the settings.
3. Run the command once in a terminal, to connect Claude Code. Then start a new session there.

The server is part of the app. When Mailbench is closed, assistants can't read anything. If you open it after starting a Claude Code session, reconnect with `/mcp` or start a new session.

Other programs can connect to `http://127.0.0.1:47612/mcp` with the header from that command. It has a private key in it, and only programs on this computer that know it can connect.

The status bar displays a permanent zoom indicator showing the current preview zoom level.

If something goes wrong, **Help > Show Log File** has the details. It never contains passwords or email texts.

## Keyboard Shortcuts

| Shortcut | Action |
|----------|--------|
| Ctrl+N | New message |
| R or Ctrl+R | Reply |
| A or Ctrl+Shift+R | Reply All |
| F or Ctrl+Shift+F | Forward |
| Ctrl+Scroll | Zoom preview |
| Ctrl++ or Ctrl+= | Zoom in |
| Ctrl+- | Zoom out |
| Ctrl+0 | Reset zoom |
| Ctrl+Enter | Send message (in compose) |
| Delete | Delete message |
| Ctrl+Z | Undo deleting or moving messages |
| Ctrl+P | Print message |
| Ctrl+Shift+B | Add BCC (in compose) |
| Escape | Clear search / Discard compose |

## License

MIT License - see [LICENSE](LICENSE) file.
