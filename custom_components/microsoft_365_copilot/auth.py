"""Microsoft Copilot authorization and token refresh."""

import asyncio
import base64
import json
import time
from collections.abc import Callable
from uuid import UUID

from aiohttp import ClientError, ClientSession, ClientTimeout

CLIENT_ID = "c0ab8ce9-e9a0-42e7-b064-33d422df41f1"
AUTHORITY = "https://login.microsoftonline.com/common/oauth2/v2.0"
SCOPES = (
    "https://substrate.office.com/sydney/M365Chat.Read "
    "https://substrate.office.com/sydney/sydney.readwrite offline_access"
)
DEVICE_SCOPES = (
    "https://substrate.office.com/sydney/.default openid profile offline_access"
)
ARTIFACT_SCOPE = "https://designerappservice.officeapps.live.com/.default"


class CopilotError(Exception):
    """A Copilot request failed without exposing provider payloads."""


class MicrosoftAuthError(CopilotError):
    """Microsoft authorization is required or was rejected."""


async def _refresh(session: ClientSession, refresh_token: str, scope: str) -> dict:
    try:
        async with session.post(
            f"{AUTHORITY}/token",
            data={
                "client_id": CLIENT_ID,
                "scope": scope,
                "grant_type": "refresh_token",
                "refresh_token": refresh_token,
            },
            timeout=ClientTimeout(total=20),
            allow_redirects=False,
        ) as response:
            body = await response.json()
            if body.get("error") in {
                "invalid_grant",
                "interaction_required",
                "invalid_client",
            }:
                raise MicrosoftAuthError("sign_in_required")
            if response.status != 200 or not body.get("access_token"):
                raise CopilotError("oauth_unavailable")
            return body
    except (ClientError, TimeoutError, ValueError):
        raise CopilotError("oauth_unavailable") from None


class OAuthSession:
    """Keep the Microsoft session current and persist refresh-token rotations."""

    def __init__(
        self,
        session: ClientSession,
        refresh_token: str,
        save_refresh_token: Callable[[str], None] | None = None,
        *,
        scope: str = SCOPES,
    ) -> None:
        self.session = session
        self.refresh_token = refresh_token
        self.save_refresh_token = save_refresh_token
        self.scope = scope
        self.access_token = ""
        self.expires = 0.0
        self._artifact_token = ""
        self._artifact_expires = 0.0
        self.lock = asyncio.Lock()

    def accept(self, data: dict) -> None:
        """Save the access token in memory and persist a rotated refresh token."""
        self.access_token = data["access_token"]
        self.expires = time.monotonic() + int(data.get("expires_in", 300))
        self._accept_rotation(data)

    def _accept_rotation(self, data: dict) -> None:
        if (rotated := data.get("refresh_token")) and rotated != self.refresh_token:
            self.refresh_token = rotated
            if self.save_refresh_token:
                self.save_refresh_token(rotated)

    async def token(self) -> str:
        """Return a current access token."""
        async with self.lock:
            if self.expires <= time.monotonic() + 60:
                self.accept(
                    await _refresh(self.session, self.refresh_token, self.scope)
                )
            return self.access_token

    async def artifact_token(self) -> str:
        """Exchange the saved refresh token for the separate Designer audience."""
        async with self.lock:
            if self._artifact_expires <= time.monotonic() + 60:
                try:
                    data = await _refresh(
                        self.session, self.refresh_token, ARTIFACT_SCOPE
                    )
                except CopilotError:
                    raise CopilotError("image_access_denied") from None
                self._accept_rotation(data)
                self._artifact_token = data["access_token"]
                self._artifact_expires = time.monotonic() + int(
                    data.get("expires_in", 300)
                )
            return self._artifact_token


def account_claims(token: str) -> tuple[str, str]:
    """Read the account and tenant routing IDs from a Microsoft-issued token."""
    try:
        encoded = token.split(".")[1]
        payload = json.loads(
            base64.urlsafe_b64decode(encoded + "=" * (-len(encoded) % 4))
        )
        return str(UUID(payload["oid"])), str(UUID(payload["tid"]))
    except (ValueError, KeyError, IndexError, TypeError, AttributeError):
        raise MicrosoftAuthError("invalid_access_token") from None
