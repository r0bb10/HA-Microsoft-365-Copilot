"""Privacy-preserving Microsoft 365 Copilot diagnostics."""

from homeassistant.config_entries import ConfigEntryState
from homeassistant.core import HomeAssistant

from . import CopilotConfigEntry
from .const import (
    AGENT_SUBENTRY,
    CONF_ADMIN_TOOLS,
    CONF_CODE_INTERPRETER,
    CONF_DEVICE_CONTROL,
    CONF_INSTRUCTIONS,
    CONF_MODEL,
    CONF_PROBE_OTHER,
    CONF_STREAMING,
    CONF_WEB_SEARCH,
    TASK_SUBENTRY,
)


async def async_get_config_entry_diagnostics(
    hass: HomeAssistant, entry: CopilotConfigEntry
) -> dict:
    """Return only the specific fields needed to diagnose the integration."""
    catalog = entry.runtime_data if entry.state is ConfigEntryState.LOADED else None
    return {
        "state": entry.state.value,
        "allow_metered_model_checks": entry.data.get(CONF_PROBE_OTHER, False),
        "agents": [
            {
                "model": agent.data.get(CONF_MODEL),
                "device_control": bool(agent.data.get(CONF_DEVICE_CONTROL)),
                "admin_tools": bool(agent.data.get(CONF_ADMIN_TOOLS)),
                "web_search": bool(agent.data.get(CONF_WEB_SEARCH)),
                "code_interpreter": bool(agent.data.get(CONF_CODE_INTERPRETER)),
                "uses_custom_instructions": bool(agent.data.get(CONF_INSTRUCTIONS)),
                "streaming_enabled": bool(agent.data.get(CONF_STREAMING))
                and not (
                    agent.data.get(CONF_DEVICE_CONTROL)
                    or agent.data.get(CONF_ADMIN_TOOLS)
                ),
            }
            for agent in entry.subentries.values()
            if agent.subentry_type == AGENT_SUBENTRY
        ],
        "ai_tasks": [
            {"model": task.data.get(CONF_MODEL)}
            for task in entry.subentries.values()
            if task.subentry_type == TASK_SUBENTRY
        ],
        "verified_chat_models": sorted(catalog.verified) if catalog else [],
        "last_model_check": catalog.last_model_check if catalog else None,
        "last_tool_check": catalog.last_tool_check if catalog else None,
        "recent_errors": list(catalog.recent_errors) if catalog else [],
    }
