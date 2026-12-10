"""Connect Microsoft Copilot with Home Assistant's device-code flow."""

import asyncio
import logging
from typing import Any
from uuid import uuid4

import probatio as pr
from homeassistant.config_entries import (
    SOURCE_REAUTH,
    SOURCE_RECONFIGURE,
    ConfigEntry,
    ConfigEntryState,
    ConfigFlowResult,
    ConfigSubentryFlow,
    SubentryFlowResult,
)
from homeassistant.const import CONF_NAME
from homeassistant.core import callback
from homeassistant.helpers.aiohttp_client import async_get_clientsession
from homeassistant.helpers.config_entry_oauth2_flow import (
    AbstractOAuth2DeviceFlowHandler,
)
from homeassistant.helpers.selector import (
    SelectOptionDict,
    SelectSelector,
    SelectSelectorConfig,
)

from .auth import DEVICE_SCOPES, CopilotError, OAuthSession, account_claims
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
from .models import async_models

LOGGER = logging.getLogger(__name__)
CONF_RECONNECT = "reconnect"
CONF_CHECK_MODELS = "check_models"
DEFAULT_NAME = "Microsoft 365 Copilot"


class MicrosoftCopilotConfigFlow(AbstractOAuth2DeviceFlowHandler, domain=DOMAIN):
    """Configure an Assist agent and optionally check its model routes."""

    VERSION = 1
    MINOR_VERSION = 2
    DOMAIN = DOMAIN

    def __init__(self) -> None:
        """Initialize setup state."""
        super().__init__()
        self.default_model: str | None = None
        self.verification: asyncio.Task[bool] | None = None
        self.model_check: asyncio.Task[str | None] | None = None
        self.oauth: OAuthSession | None = None
        self.approved_account: tuple[str, str] | None = None
        self.failure = "copilot_access_required"

    @classmethod
    @callback
    def async_get_supported_subentry_types(
        cls, config_entry: ConfigEntry
    ) -> dict[str, type[ConfigSubentryFlow]]:
        """Allow independent Assist agents under the connected account."""
        return {AGENT_SUBENTRY: CopilotAgentFlow}

    @property
    def logger(self) -> logging.Logger:
        """Return the logger used by Home Assistant's OAuth flow."""
        return LOGGER

    @property
    def extra_authorize_data(self) -> dict[str, str]:
        """Ask Microsoft for delegated Copilot access."""
        return {"scope": DEVICE_SCOPES}

    async def async_step_reauth(self, _: dict[str, Any]) -> ConfigFlowResult:
        """Allow the user to reconnect the existing account."""
        return await self.async_step_reauth_confirm()

    async def async_step_reauth_confirm(
        self, user_input: dict[str, Any] | None = None
    ) -> ConfigFlowResult:
        """Request a fresh code after confirmation."""
        if user_input is None:
            return self.async_show_form(step_id="reauth_confirm")
        return await self.async_step_pick_implementation()

    async def async_oauth_create_entry(self, data: dict) -> ConfigFlowResult:
        """Validate the Copilot token after successful device authorization."""
        token = data["token"]
        refresh_token = token.get("refresh_token")
        if not isinstance(refresh_token, str) or not refresh_token:
            return self.async_abort(reason="copilot_access_required")
        try:
            self.approved_account = account_claims(token["access_token"])
        except CopilotError:
            return self.async_abort(reason="copilot_access_required")
        session = async_get_clientsession(self.hass)
        self.oauth = OAuthSession(session, refresh_token, scope=DEVICE_SCOPES)
        return await self.async_step_verify()

    async def async_step_verify(
        self, user_input: dict[str, Any] | None = None
    ) -> ConfigFlowResult:
        """Keep the token exchange off the OAuth response path."""
        if self.verification is None:
            self.verification = self.hass.async_create_background_task(
                self._verify(), "Verify Microsoft 365 Copilot sign-in"
            )
        if not self.verification.done():
            return self.async_show_progress(
                step_id="verify",
                progress_action="checking_sign_in",
                progress_task=self.verification,
            )
        return self.async_show_progress_done(
            next_step_id="finish" if self.verification.result() else "failed"
        )

    async def _verify(self) -> bool:
        assert self.oauth is not None
        try:
            access_token = await self.oauth.token()
            if account_claims(access_token) != self.approved_account:
                self.failure = "wrong_account"
                return False
        except CopilotError as err:
            LOGGER.info("Copilot token exchange after device sign-in failed: %s", err)
            self.failure = "copilot_token_unavailable"
            return False

        assert self.approved_account is not None
        oid, tenant = self.approved_account
        account_id = f"{tenant}:{oid}"
        if self.source in (SOURCE_REAUTH, SOURCE_RECONFIGURE):
            entry = self._get_existing_entry()
            if entry.unique_id and entry.unique_id != account_id:
                self.failure = "wrong_account"
                return False
            return True
        if self.hass.config_entries.async_entry_for_domain_unique_id(
            DOMAIN, account_id
        ):
            self.failure = "already_configured"
            return False

        try:
            self.default_model = next(iter(await async_models(self.hass, False)), None)
            if self.default_model:
                return True
        except (OSError, TypeError, ValueError, KeyError) as err:
            LOGGER.info(
                "Could not load the Copilot model catalog: %s", type(err).__name__
            )
        self.failure = "model_catalog_unavailable"
        return False

    async def async_step_failed(
        self, user_input: dict[str, Any] | None = None
    ) -> ConfigFlowResult:
        """Report which part of account linking failed."""
        return self.async_abort(reason=self.failure)

    async def async_step_finish(
        self, user_input: dict[str, Any] | None = None
    ) -> ConfigFlowResult:
        """Save the account and create a default agent for new connections."""
        assert self.oauth is not None and self.approved_account is not None
        oid, tenant = self.approved_account
        account_id = f"{tenant}:{oid}"
        await self.async_set_unique_id(account_id)
        revision = uuid4().hex
        data = {
            CONF_OAUTH: self.oauth.refresh_token,
            CONF_DEVICE_AUTH: True,
            CONF_AUTH_REVISION: revision,
            CONF_MODEL_CACHE_ID: revision,
        }
        if self.source in (SOURCE_REAUTH, SOURCE_RECONFIGURE):
            entry = self._get_existing_entry()
            if entry.unique_id:
                self._abort_if_unique_id_mismatch(reason="wrong_account")
            if entry.unique_id == account_id:
                data[CONF_MODEL_CACHE_ID] = entry.data.get(
                    CONF_MODEL_CACHE_ID, entry.data[CONF_AUTH_REVISION]
                )
            return self.async_update_reload_and_abort(
                entry, data_updates=data, unique_id=account_id
            )
        self._abort_if_unique_id_configured()
        assert self.default_model is not None
        return self.async_create_entry(
            title=DEFAULT_NAME,
            data=data,
            subentries=[
                {
                    "subentry_type": AGENT_SUBENTRY,
                    "title": DEFAULT_NAME,
                    "unique_id": None,
                    "data": {CONF_MODEL: self.default_model},
                }
            ],
        )

    def _get_existing_entry(self) -> ConfigEntry:
        if self.source == SOURCE_REAUTH:
            return self._get_reauth_entry()
        return self._get_reconfigure_entry()

    async def async_step_reconfigure(
        self, user_input: dict[str, Any] | None = None
    ) -> ConfigFlowResult:
        """Manage the account and start optional model checks."""
        entry = self._get_reconfigure_entry()
        catalog = entry.runtime_data if entry.state is ConfigEntryState.LOADED else None
        error = None
        if self.model_check is not None:
            error = self.model_check.result()
            self.model_check = None
        if user_input is not None:
            if user_input[CONF_RECONNECT]:
                return await self.async_step_pick_implementation()
            if user_input[CONF_CHECK_MODELS]:
                return await self.async_step_check_models()
            if (
                catalog
                and not user_input[CONF_PROBE_OTHER]
                and any(
                    (route := catalog.routes.get(agent.data.get(CONF_MODEL)))
                    and route.metered
                    for agent in entry.subentries.values()
                )
            ):
                error = "metered_model_selected"
            else:
                return self.async_update_reload_and_abort(
                    entry, data_updates={CONF_PROBE_OTHER: user_input[CONF_PROBE_OTHER]}
                )
        return self.async_show_form(
            step_id="reconfigure",
            data_schema=pr.Schema(
                {
                    pr.Required(
                        CONF_PROBE_OTHER,
                        default=entry.data.get(CONF_PROBE_OTHER, False),
                    ): bool,
                    pr.Required(CONF_CHECK_MODELS, default=False): bool,
                    pr.Required(CONF_RECONNECT, default=False): bool,
                }
            ),
            errors={"base": error} if error else None,
            description_placeholders={
                "verified_count": str(len(catalog.verified) if catalog else 0)
            },
        )

    async def async_step_check_models(
        self, user_input: dict[str, Any] | None = None
    ) -> ConfigFlowResult:
        """Run model checks only after the user asks for them."""
        if self.model_check is None:
            entry = self._get_reconfigure_entry()
            if entry.state is not ConfigEntryState.LOADED:
                return self.async_abort(reason="entry_not_loaded")
            self.model_check = self.hass.async_create_background_task(
                entry.runtime_data.check_models(), "Check Microsoft 365 Copilot models"
            )
        if not self.model_check.done():
            return self.async_show_progress(
                step_id="check_models",
                progress_action="checking_models",
                progress_task=self.model_check,
            )
        return self.async_show_progress_done(next_step_id="reconfigure")


class CopilotAgentFlow(ConfigSubentryFlow):
    """Create or edit a conversation agent for the connected account."""

    async def async_step_user(
        self,
        user_input: dict[str, Any] | None = None,
    ) -> SubentryFlowResult:
        """Add a new Assist agent."""
        return self._agent_form("user", user_input)

    async def async_step_reconfigure(
        self, user_input: dict[str, Any] | None = None
    ) -> SubentryFlowResult:
        """Edit an existing Assist agent."""
        return self._agent_form("reconfigure", user_input)

    def _agent_form(
        self, step_id: str, user_input: dict[str, Any] | None
    ) -> SubentryFlowResult:
        entry = self._get_entry()
        if entry.state is not ConfigEntryState.LOADED:
            return self.async_abort(reason="entry_not_loaded")
        catalog = entry.runtime_data
        models = catalog.selectable
        if not models:
            return self.async_abort(reason="model_catalog_unavailable")

        subentry = (
            self._get_reconfigure_subentry() if step_id == "reconfigure" else None
        )
        settings = subentry.data if subentry else {}
        errors = None
        if user_input is not None:
            name = user_input[CONF_NAME].strip()
            if not name:
                errors = {CONF_NAME: "name_required"}
            elif user_input[CONF_MODEL] not in models:
                errors = {CONF_MODEL: "model_unavailable"}
            else:
                data = {
                    key: value for key, value in user_input.items() if key != CONF_NAME
                }
                if subentry:
                    return self.async_update_and_abort(
                        entry, subentry, title=name, data=data
                    )
                return self.async_create_entry(title=name, data=data)

        current = settings.get(CONF_MODEL)
        options = [
            SelectOptionDict(
                value=key,
                label=model.label
                if key in catalog.verified
                else f"{model.label} (not verified)",
            )
            for key, model in models.items()
        ]
        return self.async_show_form(
            step_id=step_id,
            data_schema=pr.Schema(
                {
                    pr.Required(
                        CONF_NAME, default=subentry.title if subentry else DEFAULT_NAME
                    ): str,
                    pr.Required(
                        CONF_MODEL,
                        default=current if current in models else next(iter(models)),
                    ): SelectSelector(SelectSelectorConfig(options=options)),
                    pr.Required(
                        CONF_DEVICE_CONTROL,
                        default=settings.get(CONF_DEVICE_CONTROL, False),
                    ): bool,
                    pr.Required(
                        CONF_ADMIN_TOOLS, default=settings.get(CONF_ADMIN_TOOLS, False)
                    ): bool,
                }
            ),
            errors=errors,
        )
