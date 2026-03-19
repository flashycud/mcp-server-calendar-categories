"""MCP server for managing calendar event categories via Microsoft Graph API."""

import json

from fastmcp import FastMCP

from mcp_server_calendar_categories import graph_client

mcp = FastMCP(
    "Calendar Categories",
    instructions="Manage Microsoft Outlook calendar event categories via the Graph API.",
)


@mcp.tool()
async def list_event_categories(event_id: str) -> str:
    """Get the current categories assigned to a calendar event.

    Args:
        event_id: The Microsoft Graph event ID.
    """
    event = await graph_client.get_event(event_id)
    categories = event.get("categories", [])
    subject = event.get("subject", "(no subject)")
    return json.dumps({"subject": subject, "categories": categories}, indent=2)


@mcp.tool()
async def set_event_categories(event_id: str, categories: list[str]) -> str:
    """Replace all categories on a calendar event with the given list.

    Args:
        event_id: The Microsoft Graph event ID.
        categories: List of category names to set (replaces existing).
    """
    event = await graph_client.update_event_categories(event_id, categories)
    return json.dumps(
        {
            "subject": event.get("subject", "(no subject)"),
            "categories": event.get("categories", []),
        },
        indent=2,
    )


@mcp.tool()
async def add_event_category(event_id: str, category: str) -> str:
    """Add a category to a calendar event, preserving existing categories.

    Args:
        event_id: The Microsoft Graph event ID.
        category: The category name to add.
    """
    event = await graph_client.get_event(event_id)
    current = event.get("categories", [])
    if category in current:
        return json.dumps(
            {"message": f"Category '{category}' already exists on this event.", "categories": current},
            indent=2,
        )
    updated = current + [category]
    event = await graph_client.update_event_categories(event_id, updated)
    return json.dumps(
        {
            "subject": event.get("subject", "(no subject)"),
            "categories": event.get("categories", []),
        },
        indent=2,
    )


@mcp.tool()
async def remove_event_category(event_id: str, category: str) -> str:
    """Remove a category from a calendar event.

    Args:
        event_id: The Microsoft Graph event ID.
        category: The category name to remove.
    """
    event = await graph_client.get_event(event_id)
    current = event.get("categories", [])
    if category not in current:
        return json.dumps(
            {"message": f"Category '{category}' not found on this event.", "categories": current},
            indent=2,
        )
    updated = [c for c in current if c != category]
    event = await graph_client.update_event_categories(event_id, updated)
    return json.dumps(
        {
            "subject": event.get("subject", "(no subject)"),
            "categories": event.get("categories", []),
        },
        indent=2,
    )


@mcp.tool()
async def list_available_categories() -> str:
    """List all available category definitions in the user's Outlook mailbox (names and colors)."""
    categories = await graph_client.get_master_categories()
    result = [{"name": c.get("displayName"), "color": c.get("color")} for c in categories]
    return json.dumps(result, indent=2)
