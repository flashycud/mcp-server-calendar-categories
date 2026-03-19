"""Microsoft Graph API client using Azure CLI token authentication."""

import json
import subprocess

import httpx

GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"


def _get_access_token() -> str:
    """Get an access token from Azure CLI."""
    result = subprocess.run(
        ["az", "account", "get-access-token", "--resource", "https://graph.microsoft.com"],
        capture_output=True,
        text=True,
        check=True,
    )
    token_data = json.loads(result.stdout)
    return token_data["accessToken"]


def _headers() -> dict[str, str]:
    return {
        "Authorization": f"Bearer {_get_access_token()}",
        "Content-Type": "application/json",
    }


async def get_event(event_id: str) -> dict:
    """Get a calendar event by ID."""
    async with httpx.AsyncClient() as client:
        resp = await client.get(
            f"{GRAPH_BASE_URL}/me/events/{event_id}",
            headers=_headers(),
            params={"$select": "id,subject,categories"},
        )
        resp.raise_for_status()
        return resp.json()


async def update_event_categories(event_id: str, categories: list[str]) -> dict:
    """Update the categories on a calendar event."""
    async with httpx.AsyncClient() as client:
        resp = await client.patch(
            f"{GRAPH_BASE_URL}/me/events/{event_id}",
            headers=_headers(),
            json={"categories": categories},
        )
        resp.raise_for_status()
        return resp.json()


async def get_master_categories() -> list[dict]:
    """Get all available category definitions for the user's mailbox."""
    async with httpx.AsyncClient() as client:
        resp = await client.get(
            f"{GRAPH_BASE_URL}/me/outlook/masterCategories",
            headers=_headers(),
        )
        resp.raise_for_status()
        return resp.json().get("value", [])
