"""Microsoft 365 Copilot for Home Assistant Assist."""

import asyncio
from collections import deque
from datetime import UTC, datetime
from types import MappingProxyType
from uuid import uuid4

from homeassistant.config_entries import ConfigEntry, ConfigSubentry
from homeassistant.const import Platform
from homeassistant.core import HomeAssistant
from homeassistant.exceptions import ConfigEntryAuthFailed, ConfigEntryNotReady
from homeassistant.helpers import entity_registry as er
from homeassistant.helpers.aiohttp_client import async_get_clientsession
from homeassistant.helpers.storage import Store

from .auth import DEVICE_SCOPES, SCOPES, CopilotError, MicrosoftAuthError, OAuthSession
from .client import CopilotClient, CopilotDailyQuota, CopilotThrottled, ModelDenied
from .const import (
    AGENT_SUBENTRY,
    CONF_ADMIN_TOOLS,
    CONF_AUTH_REVISION,
    CONF_DEVICE_AUTH,
    CONF_DEVICE_CONTROL,
    CONF_MODEL,
    CONF_MODEL_CACHE_ID,
    CONF_OAUTH,
    CONF_PROBE_OTHER,
    DOMAIN,
)
from .models import Model, async_models

PLATFORMS = [Platform.CONVERSATION, Platform.AI_TASK]

type CopilotConfigEntry = ConfigEntry[ModelCatalog]


class ModelCatalog:
    """Persist account-specific results from explicit model checks."""

    def __init__(
        self, hass: HomeAssistant, entry: CopilotConfigEntry, client: CopilotClient
    ) -> None:
        """Initialize the model catalog for one Microsoft account."""
        self.hass = hass
        self.entry = entry
        self.client = client
        self.store = Store[dict](hass, 1, f"{DOMAIN}.{entry.entry_id}")
        self.auth_revision = entry.data[CONF_AUTH_REVISION]
        self.cache_id = entry.data.get(CONF_MODEL_CACHE_ID, self.auth_revision)
        self.verified: set[str] = set()
        self.routes: dict[str, Model] = {}
        self.lock = asyncio.Lock()
        self.auth_required = False
        self.last_model_check: dict[str, str] | None = None
        self.last_tool_check: dict[str, str] | None = None
        self.recent_errors: deque[dict[str, str]] = deque(maxlen=10)

    def record_error(self, category: str) -> None:
        """Record a fixed error category without provider or user data."""
        self.recent_errors.append(
            {"category": category, "at": datetime.now(UTC).isoformat()}
        )

    async def load(self) -> None:
        """Load the catalog only if it belongs to the current sign-in."""
        self.routes = await async_models(
            self.hass, self.entry.data.get(CONF_PROBE_OTHER, False)
        )
        data = await self.store.async_load()
        if (
            data
            and data.get(CONF_MODEL_CACHE_ID, data.get(CONF_AUTH_REVISION))
            == self.cache_id
        ):
            matching = {
                key
                for key, route in self.routes.items()
                if data.get("routes", {}).get(key) == [route.tone, route.paid]
            }
            self.verified = set(data["verified"]) & matching
            self.last_model_check = data.get("last_model_check")
            self.last_tool_check = data.get("last_tool_check")
            if (
                self.last_tool_check
                and self.last_tool_check.get("model") not in matching
            ):
                self.last_tool_check = None

    @property
    def selectable(self) -> dict[str, Model]:
        """Offer the starting route even before the first manual check."""
        default = next(iter(self.routes), None)
        return {
            key: route
            for key, route in self.routes.items()
            if key == default or key in self.verified
        }

    async def save(self) -> None:
        """Persist the verified list for this loaded account."""
        if (
            self.entry.runtime_data is not self
            or self.auth_revision != self.entry.data[CONF_AUTH_REVISION]
        ):
            return
        await self.store.async_save(
            {
                CONF_MODEL_CACHE_ID: self.cache_id,
                "verified": sorted(self.verified),
                "last_model_check": self.last_model_check,
                "last_tool_check": self.last_tool_check,
                "routes": {
                    key: [route.tone, route.paid] for key, route in self.routes.items()
                },
            }
        )

    def require_sign_in(self) -> None:
        """Start Home Assistant's reauthentication flow once."""
        if not self.auth_required:
            self.auth_required = True
            self.entry.async_start_reauth_if_available(self.hass)

    async def check_models(self) -> str | None:
        """Probe once per eligible route, stopping on account or service errors."""
        if self.lock.locked():
            return "check_already_running"
        if self.auth_required:
            return "check_sign_in_required"
        async with self.lock:
            result = "check_interrupted"
            try:
                result = await self._check_models()
            finally:
                self.last_model_check = {
                    "result": result or "completed",
                    "at": datetime.now(UTC).isoformat(),
                }
                await self.save()
            return result

    async def _check_models(self) -> str | None:
        try:
            routes = await async_models(
                self.hass, self.entry.data.get(CONF_PROBE_OTHER, False)
            )
        except (OSError, ValueError, TypeError, KeyError):
            return "check_failed"
        self.verified.intersection_update(
            key for key, route in routes.items() if self.routes.get(key) == route
        )
        if self.last_tool_check:
            model_id = self.last_tool_check["model"]
            if self.routes.get(model_id) != routes.get(model_id):
                self.last_tool_check = None
        self.routes = routes
        try:
            for key, route in routes.items():
                if self.entry.runtime_data is not self:
                    return "check_interrupted"
                try:
                    await self.client.probe(route)
                except ModelDenied:
                    self.verified.discard(key)
                except CopilotError as err:
                    if str(err) not in {
                        "turn_rejected",
                        "empty_response",
                        "disengaged",
                    }:
                        raise
                else:
                    self.verified.add(key)
        except MicrosoftAuthError:
            self.require_sign_in()
            return "check_sign_in_required"
        except CopilotDailyQuota:
            return "check_daily_quota"
        except CopilotThrottled:
            return "check_throttled"
        except CopilotError:
            return "check_failed"
        return None


async def async_setup_entry(hass: HomeAssistant, entry: CopilotConfigEntry) -> bool:
    """Set up an Assist agent without sending a Copilot chat turn."""
    if CONF_OAUTH not in entry.data:
        raise ConfigEntryAuthFailed(
            "Link your Microsoft account using the new sign-in flow"
        )
    auth_revision = entry.data[CONF_AUTH_REVISION]

    def save_refresh_token(refresh_token: str) -> None:
        if entry.data.get(CONF_AUTH_REVISION) == auth_revision:
            hass.config_entries.async_update_entry(
                entry, data={**entry.data, CONF_OAUTH: refresh_token}
            )

    session = async_get_clientsession(hass)
    scope = DEVICE_SCOPES if entry.data.get(CONF_DEVICE_AUTH) else SCOPES
    oauth = OAuthSession(
        session, entry.data[CONF_OAUTH], save_refresh_token, scope=scope
    )
    client = CopilotClient(
        session, oauth.token, get_artifact_token=oauth.artifact_token
    )
    catalog = entry.runtime_data = ModelCatalog(hass, entry, client)
    try:
        await catalog.load()
    except (OSError, ValueError, TypeError, KeyError):
        raise ConfigEntryNotReady(
            "The Copilot model catalog could not be loaded"
        ) from None
    await hass.config_entries.async_forward_entry_setups(entry, PLATFORMS)

    def subentry_settings() -> dict:
        # HA updates ConfigSubentry objects in place on reconfigure.
        return {
            key: (value.title, value.data) for key, value in entry.subentries.items()
        }

    subentries = subentry_settings()

    async def reload_subentries(hass: HomeAssistant, entry: CopilotConfigEntry) -> None:
        nonlocal subentries
        current = subentry_settings()
        if current != subentries:
            subentries = current
            await hass.config_entries.async_reload(entry.entry_id)

    # OAuth token rotation also updates the parent entry. Only subentry changes
    # should recreate the entities.
    entry.async_on_unload(entry.add_update_listener(reload_subentries))
    return True


async def async_unload_entry(hass: HomeAssistant, entry: CopilotConfigEntry) -> bool:
    """Unload the Assist agent."""
    return await hass.config_entries.async_unload_platforms(entry, PLATFORMS)


async def async_migrate_entry(hass: HomeAssistant, entry: CopilotConfigEntry) -> bool:
    """Move the existing agent into a subentry without changing its entity ID."""
    if entry.version != 1:
        return False
    if entry.minor_version >= 2:
        return True

    data = dict(entry.data)
    agent_data = {
        CONF_MODEL: data.pop(CONF_MODEL, "m365/quick"),
        CONF_DEVICE_CONTROL: data.pop(CONF_DEVICE_CONTROL, False),
        CONF_ADMIN_TOOLS: data.pop(CONF_ADMIN_TOOLS, False),
    }
    subentry = next(
        (
            item
            for item in entry.subentries.values()
            if item.unique_id == entry.entry_id
        ),
        None,
    )
    if subentry is None:
        subentry = ConfigSubentry(
            data=MappingProxyType(agent_data),
            subentry_type=AGENT_SUBENTRY,
            title=entry.title,
            unique_id=entry.entry_id,
        )
        hass.config_entries.async_add_subentry(entry, subentry)

    registry = er.async_get(hass)
    if entity_id := registry.async_get_entity_id(
        "conversation", DOMAIN, entry.entry_id
    ):
        registry.async_update_entity(
            entity_id,
            config_subentry_id=subentry.subentry_id,
            new_unique_id=subentry.subentry_id,
        )
    data.setdefault(CONF_AUTH_REVISION, uuid4().hex)
    data.setdefault(CONF_MODEL_CACHE_ID, data[CONF_AUTH_REVISION])
    hass.config_entries.async_update_entry(entry, data=data, minor_version=2)
    return True


async def async_remove_entry(hass: HomeAssistant, entry: CopilotConfigEntry) -> None:
    """Remove the cached model catalog."""
    await Store(hass, 1, f"{DOMAIN}.{entry.entry_id}").async_remove()
