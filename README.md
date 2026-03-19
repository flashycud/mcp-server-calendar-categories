# mcp-server-calendar-categories

An MCP server for managing Microsoft Outlook calendar event categories via the Microsoft Graph API.

## Features

- **list_event_categories** — Get current categories on a calendar event
- **set_event_categories** — Replace all categories on an event
- **add_event_category** — Add a category (preserving existing ones)
- **remove_event_category** — Remove a specific category
- **list_available_categories** — List all category definitions in your mailbox (names + colors)

## Prerequisites

- Python 3.12+
- [uv](https://docs.astral.sh/uv/)
- Azure CLI (`az`) logged in with access to Microsoft Graph

## Authentication

Uses Azure CLI tokens — run `az login` before starting the server.

## Usage

### Copilot CLI

Add to `~/.copilot/mcp-config.json`:

```json
{
  "calendar-categories": {
    "command": "uv",
    "args": ["run", "--with-editable", "/path/to/mcp-server-calendar-categories", "mcp-server-calendar-categories"],
    "type": "stdio"
  }
}
```

### Standalone

```bash
uv run mcp-server-calendar-categories
```

## License

MIT
