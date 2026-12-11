"""Verify Copilot AI Tasks through Home Assistant without Microsoft credentials."""

import base64
import json
import socket
import unittest
from importlib import import_module
from pathlib import Path
from tempfile import TemporaryDirectory
from types import MappingProxyType, SimpleNamespace
from unittest.mock import AsyncMock, MagicMock, Mock, patch

import probatio
from aiohttp import WSMsgType
from homeassistant import loader
from homeassistant.bootstrap import async_from_config_dict
from homeassistant.components import ai_task
from homeassistant.components.ai_task.const import DATA_PREFERENCES
from homeassistant.config_entries import SOURCE_RECONFIGURE, SOURCE_USER, ConfigEntry
from homeassistant.core import HomeAssistant
from homeassistant.exceptions import HomeAssistantError
from homeassistant.helpers.selector import TextSelector
from microsoft_365_copilot.auth import ARTIFACT_SCOPE, DEVICE_SCOPES, OAuthSession
from microsoft_365_copilot.client import SEPARATOR
from microsoft_365_copilot.const import DOMAIN, TASK_SUBENTRY

PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jR00AAAAASUVORK5CYII="
)
IMAGE_URL = (
    "https://designerapp.officeapps.live.com/designerapp/document.ashx?path=test"
)


async def chunks(*parts):
    for part in parts:
        yield part


def response_context(status, content_type, *parts):
    context = MagicMock()
    context.__aenter__.return_value = SimpleNamespace(
        status=status,
        content_type=content_type,
        content=SimpleNamespace(iter_chunked=lambda size: chunks(*parts)),
    )
    return context


class AITaskTests(unittest.IsolatedAsyncioTestCase):
    """Run the actual config-subentry flows, native task APIs and Copilot parser."""

    async def asyncSetUp(self):
        config_dir = self.enterContext(TemporaryDirectory())
        self.media_dir = Path(config_dir, "media")
        self.media_dir.mkdir()
        (self.media_dir / "sample.png").write_bytes(PNG)
        self.hass = HomeAssistant(config_dir)
        self.hass.config.skip_pip = True
        loader.async_setup(self.hass)
        with socket.socket() as listener:
            listener.bind(("127.0.0.1", 0))
            port = listener.getsockname()[1]
        config = {
            "homeassistant": {"media_dirs": {"local": str(self.media_dir)}},
            "http": {"server_host": ["127.0.0.1"], "server_port": port},
            "conversation": {},
        }
        with patch("homeassistant.bootstrap.DEFAULT_INTEGRATIONS", set()):
            self.assertIsNotNone(await async_from_config_dict(config, self.hass))
        await self.hass.async_start()
        self.addAsyncCleanup(self.hass.async_stop)
        self.entry = ConfigEntry(
            domain=DOMAIN,
            title="Test Copilot",
            data={"auth_revision": "test", "oauth": "unused"},
            options=None,
            source=SOURCE_USER,
            version=1,
            minor_version=2,
            discovery_keys=MappingProxyType({}),
            unique_id="test-account",
            subentries_data=None,
        )
        await self.hass.config_entries.async_add(self.entry)
        client = self.entry.runtime_data.client
        oauth_class = type(client.get_access_token.__self__)
        self.auth = self.enterContext(
            patch.object(
                oauth_class, "token", new_callable=AsyncMock, return_value="mock-chat"
            )
        )
        self.artifact = self.enterContext(
            patch.object(
                oauth_class,
                "artifact_token",
                new_callable=AsyncMock,
                return_value="mock-designer",
            )
        )
        self.enterContext(
            patch.object(
                import_module(type(client).__module__),
                "account_claims",
                return_value=("user", "tenant"),
            )
        )
        flow = self.hass.config_entries.subentries
        result = await flow.async_init(
            (self.entry.entry_id, TASK_SUBENTRY), context={"source": SOURCE_USER}
        )
        await flow.async_configure(
            result["flow_id"], {"name": "Test AI Task", "model": "m365/quick"}
        )
        await self.hass.async_block_till_done()
        self.subentry = next(iter(self.entry.subentries.values()))
        self.entity_id = "ai_task.test_ai_task"
        self.assertIsNotNone(self.hass.states.get(self.entity_id))
        self.auth.assert_not_awaited()
        self.artifact.assert_not_awaited()
        self.client = self.entry.runtime_data.client
        self.session = Mock()
        self.client.session = self.session

    def setup_turn(self, *frames):
        self.websocket = MagicMock(send_str=AsyncMock())
        self.websocket.__aiter__.return_value = [
            SimpleNamespace(
                type=WSMsgType.TEXT,
                data=SEPARATOR.join(
                    json.dumps(item) for item in ({}, *frames, {"type": 3})
                )
                + SEPARATOR,
            )
        ]
        self.session.ws_connect.return_value.__aenter__ = AsyncMock(
            return_value=self.websocket
        )
        self.session.ws_connect.return_value.__aexit__ = AsyncMock(return_value=False)

    def setup_text(self, text):
        self.setup_turn(
            {"type": 2, "item": {"result": {"value": "Success", "message": text}}}
        )

    def sent_invocation(self):
        return json.loads(
            self.websocket.send_str.await_args_list[1].args[0].split(SEPARATOR)[0]
        )["arguments"][0]

    async def test_data_and_decisions_can_be_selected_as_defaults(self):
        self.hass.data[DATA_PREFERENCES].async_set_preferences(
            gen_data_entity_id=self.entity_id, evaluate_entity_id=self.entity_id
        )
        self.setup_text("Morning routine")
        result = await ai_task.async_generate_data(
            self.hass, task_name="title", instructions="Suggest a name"
        )
        self.assertEqual(result.data, "Morning routine")
        self.assertEqual(self.sent_invocation()["message"]["text"], "Suggest a name")
        self.auth.assert_awaited_once()
        self.artifact.assert_not_awaited()

        self.setup_text('```json\n{"title":"Morning routine"}\n```')
        result = await ai_task.async_generate_data(
            self.hass,
            task_name="structured title",
            instructions="Suggest a name",
            structure=probatio.Schema({probatio.Required("title"): TextSelector()}),
        )
        self.assertEqual(result.data, {"title": "Morning routine"})
        self.assertIn('"title"', self.sent_invocation()["message"]["text"])
        self.assertNotIn("plugins", self.sent_invocation())

        self.setup_text(
            '{"ready":0.8,"room":{"kitchen":0.7,"hall":0.3},"level":[0.25,0.75]}'
        )
        result = await ai_task.async_evaluate(
            self.hass,
            task_name="check",
            state={"note": "The kitchen is nearly ready"},
            questions={
                "ready": {"type": "noul", "instructions": "Is it ready?"},
                "room": {
                    "type": "choice",
                    "instructions": "Which room?",
                    "criteria": {"kitchen": "Kitchen", "hall": "Hall"},
                },
                "level": {
                    "type": "score",
                    "instructions": "How ready?",
                    "criteria": ["Not ready", "Ready"],
                },
            },
        )
        self.assertEqual(result.answers["ready"], ai_task.NoulAnswer(noul=0.8))
        self.assertEqual(result.answers["room"].choice, "kitchen")
        self.assertEqual(result.answers["level"].score, 0.75)
        self.assertEqual(self.session.ws_connect.call_count, 3)

    async def test_rejects_bad_json_and_invalid_decisions_without_retry(self):
        structure = probatio.Schema({probatio.Required("title"): TextSelector()})
        for reply in ('{"title":"One","title":"Two"}', '{"unexpected":"One"}', "{}"):
            self.setup_text(reply)
            with self.assertRaisesRegex(HomeAssistantError, "requested format"):
                await ai_task.async_generate_data(
                    self.hass,
                    entity_id=self.entity_id,
                    task_name="title",
                    instructions="Suggest a name",
                    structure=structure,
                )
        self.setup_text('{"ready":true}')
        with self.assertRaisesRegex(HomeAssistantError, "invalid decision results"):
            await ai_task.async_evaluate(
                self.hass,
                entity_id=self.entity_id,
                task_name="check",
                state="It is ready",
                questions={"ready": {"type": "noul", "instructions": "Is it ready?"}},
            )
        self.assertEqual(self.session.ws_connect.call_count, 4)

    async def test_image_default_uploads_reference_and_returns_real_media(self):
        self.hass.data[DATA_PREFERENCES].async_set_preferences(
            gen_image_entity_id=self.entity_id
        )
        self.setup_turn(
            {
                "type": 1,
                "target": "update",
                "arguments": [
                    {
                        "messages": [
                            {
                                "author": "bot",
                                "messageType": "Progress",
                                "contentType": "GraphicArt",
                                "contentGenerationProgressList": [
                                    {"status": 1, "ImageReferenceUrls": ["ignored"]}
                                ],
                            }
                        ]
                    }
                ],
            },
            {
                "type": 2,
                "item": {
                    "messages": [
                        {
                            "author": "bot",
                            "messageType": "Progress",
                            "contentType": "GraphicArt",
                            "contentGenerationProgressList": [
                                {"status": 2, "ImageReferenceUrls": [IMAGE_URL]}
                            ],
                        }
                    ]
                },
            },
        )
        self.session.post.return_value = response_context(
            200, "application/json", b'{"doc', b'Id":"image-id"}'
        )
        self.session.get.return_value = response_context(
            200, "image/png", PNG[:20], PNG[20:]
        )
        result = await ai_task.async_generate_image(
            self.hass,
            task_name="draw",
            instructions="Draw a lighthouse",
            attachments=[
                {"media_content_id": "media-source://media_source/local/sample.png"}
            ],
        )
        self.assertTrue(result["media_source_id"].startswith("media-source://ai_task/"))
        self.assertEqual(result["mime_type"], "image/png")
        invocation = self.sent_invocation()
        self.assertEqual(invocation["tone"], "magic")
        self.assertEqual(
            self.session.ws_connect.call_args.kwargs["params"]["licenseType"], "Starter"
        )
        self.assertIn("GenerateGraphicArt", invocation["allowedMessageTypes"])
        self.assertIn("cwc_flux_image", invocation["optionsSets"])
        self.assertEqual(
            invocation["message"]["messageAnnotations"][0]["id"], "image-id"
        )
        self.assertEqual(
            dict(self.session.post.call_args.kwargs["data"])["conversationId"],
            invocation["conversationId"],
        )
        self.assertEqual(
            self.session.post.call_args.kwargs["headers"]["Authorization"],
            "Bearer mock-chat",
        )
        self.session.get.assert_called_once()
        self.assertEqual(self.session.get.call_args.args[0], IMAGE_URL)
        self.assertEqual(
            self.session.get.call_args.kwargs["headers"]["Authorization"],
            "Bearer mock-designer",
        )
        self.assertFalse(self.session.get.call_args.kwargs["allow_redirects"])
        self.assertEqual(
            len([p for p in self.media_dir.rglob("*.png") if p.read_bytes() == PNG]), 2
        )

    async def test_image_rejects_unexpected_host_and_classifies_quota(self):
        self.setup_turn(
            {
                "type": 2,
                "item": {
                    "messages": [
                        {
                            "author": "bot",
                            "messageType": "Progress",
                            "contentType": "GraphicArt",
                            "contentGenerationProgressList": [
                                {
                                    "status": 2,
                                    "ImageReferenceUrls": [
                                        "https://untrusted.invalid/image.png"
                                    ],
                                }
                            ],
                        }
                    ]
                },
            }
        )
        with self.assertRaisesRegex(HomeAssistantError, "Designer image URL"):
            await ai_task.async_generate_image(
                self.hass,
                entity_id=self.entity_id,
                task_name="draw",
                instructions="Draw a cat",
            )
        self.setup_text("Sorry, I can’t generate any more images today.")
        with self.assertRaisesRegex(HomeAssistantError, "image generation limit"):
            await ai_task.async_generate_image(
                self.hass,
                entity_id=self.entity_id,
                task_name="draw",
                instructions="Draw a cat",
            )
        self.session.get.assert_not_called()
        self.assertEqual(self.session.ws_connect.call_count, 2)

    async def test_image_does_not_send_turn_when_designer_credentials_fail(self):
        error_type = import_module(type(self.client).__module__).CopilotError
        self.artifact.side_effect = error_type("image_access_denied")
        with self.assertRaisesRegex(
            HomeAssistantError, "Designer did not grant access"
        ):
            await ai_task.async_generate_image(
                self.hass,
                entity_id=self.entity_id,
                task_name="draw",
                instructions="Draw a cat",
            )
        self.session.ws_connect.assert_not_called()
        self.auth.assert_not_awaited()

    async def test_reconfigure_keeps_entity_without_chat_or_image_probe(self):
        flow = self.hass.config_entries.subentries
        result = await flow.async_init(
            (self.entry.entry_id, TASK_SUBENTRY),
            context={
                "source": SOURCE_RECONFIGURE,
                "subentry_id": self.subentry.subentry_id,
            },
        )
        result = await flow.async_configure(
            result["flow_id"], {"name": "Renamed AI Task", "model": "m365/quick"}
        )
        self.assertEqual(result["reason"], "reconfigure_successful")
        await self.hass.async_block_till_done()
        self.assertEqual(
            self.hass.states.get(self.entity_id).attributes["friendly_name"],
            "Renamed AI Task",
        )
        self.auth.assert_not_awaited()
        self.artifact.assert_not_awaited()


class DesignerAuthTests(unittest.IsolatedAsyncioTestCase):
    async def test_designer_and_chat_tokens_are_cached_separately(self):
        save = Mock()
        oauth = OAuthSession(Mock(), "initial", save, scope=DEVICE_SCOPES)
        with patch(
            "microsoft_365_copilot.auth._refresh",
            side_effect=[
                {"access_token": "chat", "refresh_token": "rotated"},
                {"access_token": "designer", "refresh_token": "rotated-again"},
            ],
        ) as refresh:
            self.assertEqual(await oauth.token(), "chat")
            self.assertEqual(await oauth.artifact_token(), "designer")
            self.assertEqual(await oauth.token(), "chat")
            self.assertEqual(await oauth.artifact_token(), "designer")
        self.assertEqual(
            [call.args[1:] for call in refresh.await_args_list],
            [("initial", DEVICE_SCOPES), ("rotated", ARTIFACT_SCOPE)],
        )
        save.assert_called_with("rotated-again")


if __name__ == "__main__":
    unittest.main()
