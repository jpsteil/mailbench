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
- **Local caching** - SQLite database for offline message access
- **Search** - Combine sender, recipient, subject, date and other filters as tags, and save them as favorites
- **Folders** - Create, rename and delete mail folders, and drag messages between them
- **Block sender/domain** - Drag messages to block folders
- **Message flagging** - Flag important messages
- **Keyboard shortcuts** - Efficient navigation and actions
- **AI summaries** - Let Claude or another assistant read and summarize your email, without being able to change it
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

Mailbench has an MCP server, which lets an assistant like Claude find and read emails: "Summarize my unread emails", or "What came in last week about the move?" It uses the accounts set up in Mailbench. It can't send, delete, move or mark anything, and emails stay unread.

**The emails it reads are sent to the company behind the assistant.** Check that this is allowed before using it for company email. Anyone can send you an email with instructions for an assistant in it, so be careful with assistants that can also do things for you without asking.

It needs Python 3.11 or newer. Add the library, then connect Claude Code:

```bash
pipx inject mailbench "mcp>=2.4,<3"
claude mcp add --scope user mailbench -- mailbench --mcp
```

For other programs, the command is `mailbench` with the argument `--mcp`.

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
