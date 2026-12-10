"""Load Copilot protocol routes independently of the verified account list."""

import json
from dataclasses import dataclass
from pathlib import Path

from homeassistant.core import HomeAssistant

CATALOG = Path(__file__).with_name("model_catalog.json")
OVERRIDE = "microsoft_365_copilot_models.json"


@dataclass(frozen=True)
class Model:
    """A model route that can be tested for account access."""

    id: str
    label: str
    tone: str
    paid: bool = False
    metered: bool = False


def _read_catalog(override: Path) -> dict[str, Model]:
    path = override if override.is_file() else CATALOG
    data = json.loads(path.read_text(encoding="utf-8"))
    models = [Model(**row) for row in data["models"]]
    return {
        f"m365/{model.id}": model
        for model in sorted(models, key=lambda model: model.id != data["default"])
    }


async def async_models(hass: HomeAssistant, metered: bool) -> dict[str, Model]:
    """Read the current route catalog and filter paid usage by preference."""
    models = await hass.async_add_executor_job(
        _read_catalog, Path(hass.config.path(OVERRIDE))
    )
    return {key: model for key, model in models.items() if metered or not model.metered}
