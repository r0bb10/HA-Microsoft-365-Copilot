"""Microsoft public-client settings for Home Assistant's device OAuth flow."""

from homeassistant.components.application_credentials import (
    DeviceFlowAuthorizationServer,
    DeviceFlowClientCredential,
)
from homeassistant.core import HomeAssistant

from .auth import AUTHORITY

OFFICE_DEVICE_CLIENT_ID = "d3590ed6-52b3-4102-aeff-aad2292ab01c"


async def async_get_device_flow_authorization_server(
    hass: HomeAssistant,
) -> DeviceFlowAuthorizationServer:
    """Return Microsoft's device and token endpoints."""
    return DeviceFlowAuthorizationServer(
        device_authorization_url=f"{AUTHORITY}/devicecode",
        token_url=f"{AUTHORITY}/token",
    )


async def async_get_device_flow_client_credential(
    hass: HomeAssistant,
) -> DeviceFlowClientCredential:
    """Return the public Office client used for device sign-in."""
    return DeviceFlowClientCredential(OFFICE_DEVICE_CLIENT_ID)
