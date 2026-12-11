"""Regression tests for the native model catalog and model probe decisions."""

import asyncio
import json
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from types import MappingProxyType, SimpleNamespace
from unittest.mock import AsyncMock, MagicMock, Mock, patch

from aiohttp import WSMsgType
from homeassistant.components.conversation import ChatLog, ConversationInput
from homeassistant.config_entries import (
    SOURCE_REAUTH,
    SOURCE_USER,
    ConfigEntryState,
    ConfigSubentry,
)
from homeassistant.core import Context
from microsoft_365_copilot import ModelCatalog
from microsoft_365_copilot.client import (
    CopilotClient,
    CopilotDailyQuota,
    CopilotThrottled,
    ModelDenied,
    _Answer,
)
from microsoft_365_copilot.config_flow import (
    CopilotAgentFlow,
    MicrosoftCopilotConfigFlow,
)
from microsoft_365_copilot.conversation import CopilotConversation
from microsoft_365_copilot.diagnostics import async_get_config_entry_diagnostics
from microsoft_365_copilot.models import Model, _read_catalog


class ModelCatalogTests(unittest.IsolatedAsyncioTestCase):
    """Test the catalog without calling Microsoft."""

    def test_new_route_can_be_added_without_changing_the_integration(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "routes.json"
            path.write_text(
                json.dumps(
                    {
                        "default": "future-model",
                        "models": [
                            {"id": "other", "label": "Other", "tone": "Other"},
                            {"id": "future-model", "label": "Future", "tone": "Future"},
                        ],
                    }
                ),
                encoding="utf-8",
            )
            routes = _read_catalog(path)
        self.assertEqual(list(routes), ["m365/future-model", "m365/other"])

    def setUp(self):
        self.routes = {
            "m365/quick": Model("quick", "Quick", "Gpt_5_5_Chat"),
            "m365/other": Model("other", "Other", "Other"),
            "m365/last": Model("last", "Last", "Last"),
        }
        self.entry = SimpleNamespace(
            data={"auth_revision": "revision", "model": "m365/quick"},
            entry_id="test",
            unique_id="tenant:user",
            subentries={},
            state=ConfigEntryState.LOADED,
        )
        with patch("microsoft_365_copilot.Store"):
            self.catalog = ModelCatalog(Mock(), self.entry, AsyncMock())
        self.catalog.store = AsyncMock()
        self.catalog.store.async_load.return_value = None
        self.entry.runtime_data = self.catalog

    async def test_sign_in_confirms_account_and_selects_quick_without_chat(self):
        flow = MicrosoftCopilotConfigFlow()
        flow.context = {"source": SOURCE_USER}
        flow.hass = Mock()
        flow.hass.config_entries.async_entry_for_domain_unique_id.return_value = None
        flow.oauth = SimpleNamespace(
            token=AsyncMock(return_value="access-token"), refresh_token="refresh-token"
        )
        flow.approved_account = ("user", "tenant")
        with (
            patch(
                "microsoft_365_copilot.config_flow.account_claims",
                return_value=flow.approved_account,
            ),
            patch(
                "microsoft_365_copilot.config_flow.async_models",
                return_value=self.routes,
            ),
            patch(
                "microsoft_365_copilot.client.CopilotClient.probe",
                new_callable=AsyncMock,
            ) as probe,
            patch(
                "microsoft_365_copilot.client.CopilotClient.complete",
                new_callable=AsyncMock,
            ) as chat,
        ):
            self.assertTrue(await flow._verify())
        flow.oauth.token.assert_awaited_once()
        probe.assert_not_awaited()
        chat.assert_not_awaited()
        self.assertEqual(flow.default_model, "m365/quick")
        flow.async_set_unique_id = AsyncMock()
        flow._abort_if_unique_id_configured = Mock()
        flow.async_create_entry = Mock()
        await flow.async_step_finish()
        created = flow.async_create_entry.call_args.kwargs
        self.assertEqual(created["subentries"][0]["data"], {"model": "m365/quick"})

    async def test_same_account_reconnect_updates_auth_without_resetting_cache(self):
        flow = MicrosoftCopilotConfigFlow()
        flow.context = {"source": SOURCE_REAUTH}
        flow.approved_account = ("user", "tenant")
        flow.oauth = SimpleNamespace(refresh_token="renewed-token")
        flow._get_existing_entry = Mock(return_value=self.entry)
        flow.async_set_unique_id = AsyncMock()
        flow._abort_if_unique_id_mismatch = Mock()
        flow.async_update_reload_and_abort = Mock()
        await flow.async_step_finish()
        updates = flow.async_update_reload_and_abort.call_args.kwargs["data_updates"]
        self.assertNotEqual(updates["auth_revision"], self.entry.data["auth_revision"])
        self.assertEqual(updates["model_cache_id"], self.entry.data["auth_revision"])
        self.assertNotIn("model", updates)

    async def test_unverified_quick_can_answer_the_first_real_conversation(self):
        catalog = self.catalog
        catalog.routes = self.routes
        catalog.client.complete.return_value = "Hi from Quick."
        subentry = ConfigSubentry(
            data=MappingProxyType({"model": "m365/quick"}),
            title="Test agent",
            subentry_type="conversation",
            unique_id=None,
        )
        agent = CopilotConversation(self.entry, subentry)
        agent.entity_id = "conversation.copilot_test"
        chat = ChatLog(Mock(data={}), "test")
        request = ConversationInput(
            "Hello", Context(), "test", None, None, "en", agent.entity_id
        )
        with patch.object(ChatLog, "async_provide_llm_data", new_callable=AsyncMock):
            result = await agent._async_handle_message(request, chat)
        self.assertEqual(result.response.speech["plain"]["speech"], "Hi from Quick.")
        catalog.client.complete.assert_awaited_once()
        catalog.client.probe.assert_not_awaited()

    async def test_opening_reconfigure_and_reloading_do_not_probe(self):
        catalog = self.catalog
        flow = MicrosoftCopilotConfigFlow()
        flow._get_reconfigure_entry = Mock(return_value=self.entry)
        with patch("microsoft_365_copilot.async_models", return_value=self.routes):
            await catalog.load()
            self.assertEqual(list(catalog.selectable), ["m365/quick"])
            self.assertEqual(catalog.verified, set())
            form = await flow.async_step_reconfigure()
            self.assertEqual(form["step_id"], "reconfigure")
            catalog.store.async_load.return_value = {
                "auth_revision": "revision",
                "verified": ["m365/other"],
                "routes": {"m365/other": ["Other", False]},
                "due": {"m365/other": 1},  # Cache written by the previous version.
            }
            await catalog.load()
        catalog.client.probe.assert_not_awaited()
        self.assertEqual(list(catalog.selectable), ["m365/quick", "m365/other"])

    async def test_manual_check_refreshes_picker_and_saves_results(self):
        catalog = self.catalog
        flow = MicrosoftCopilotConfigFlow()
        flow.hass = Mock()
        flow.hass.async_create_background_task.side_effect = lambda coro, name: (
            asyncio.create_task(coro)
        )
        flow._get_reconfigure_entry = Mock(return_value=self.entry)
        catalog.client.probe.side_effect = [None, ModelDenied(), None]
        with patch("microsoft_365_copilot.async_models", return_value=self.routes):
            await catalog.load()
            progress = await flow.async_step_reconfigure(
                {"check_models": True, "reconnect": False}
            )
            self.assertEqual(progress["step_id"], "check_models")
            await flow.model_check
            done = await flow.async_step_check_models()
            self.assertEqual(done["step_id"], "reconfigure")
            form = await flow.async_step_reconfigure()
        self.assertEqual(form["description_placeholders"]["verified_count"], "2")
        self.assertEqual(catalog.client.probe.await_count, 3)
        self.assertEqual(list(catalog.selectable), ["m365/quick", "m365/last"])
        self.assertEqual(
            catalog.store.async_save.await_args.args[0]["verified"],
            ["m365/last", "m365/quick"],
        )

    async def test_temporary_failure_keeps_verified_model_but_license_denial_removes_it(
        self,
    ):
        catalog = self.catalog
        catalog.routes = self.routes
        catalog.verified = {"m365/quick"}
        catalog.client.probe.side_effect = CopilotThrottled("throttled")
        with patch("microsoft_365_copilot.async_models", return_value=self.routes):
            self.assertEqual(await catalog.check_models(), "check_throttled")
            self.assertEqual(catalog.verified, {"m365/quick"})
            catalog.client.probe.side_effect = [
                ModelDenied("model_not_licensed"),
                None,
                None,
            ]
            self.assertIsNone(await catalog.check_models())
        self.assertEqual(catalog.verified, {"m365/other", "m365/last"})

    def test_microsoft_license_denial_does_not_count_as_a_model_answer(self):
        answer = _Answer()
        answer.update({"result": {"errorCode": "PremiumModelUnavailableForLicense"}})
        with self.assertRaises(ModelDenied):
            answer.check_result(None)

    async def test_daily_quota_pauses_probes_without_unverifying_models(self):
        catalog = self.catalog
        catalog.routes = self.routes
        catalog.verified = {"m365/last"}
        catalog.client.probe.side_effect = [None, CopilotDailyQuota("daily_chat_limit")]
        with patch("microsoft_365_copilot.async_models", return_value=self.routes):
            self.assertEqual(await catalog.check_models(), "check_daily_quota")
        self.assertEqual(catalog.verified, {"m365/quick", "m365/last"})
        self.assertEqual(catalog.client.probe.await_count, 2)

    def test_microsoft_daily_quota_is_classified_separately(self):
        answer = _Answer()
        answer.update(
            {
                "result": {
                    "value": "OutOfCredits",
                    "errorCode": "TotalTurnDailyQuotaExhausted",
                }
            }
        )
        with self.assertRaises(CopilotDailyQuota):
            answer.check_result(None)

    def test_final_snapshot_wins_over_longer_partial_reply(self):
        answer = _Answer()
        answer.update(
            {"messages": [{"author": "bot", "text": "A longer first draft."}]}
        )
        answer.update({"writeAtCursor": "An even longer series of deltas."})
        answer.update(
            {"messages": [{"author": "bot", "text": "Final answer."}]}, final=True
        )
        self.assertEqual(answer.text, "Final answer.")

    async def test_provider_tools_are_independent_and_off_by_default(self):
        model = self.routes["m365/quick"]
        cases = [
            ({}, False, False),
            ({"web_search": True}, True, False),
            ({"code_interpreter": True}, False, True),
            ({"web_search": True, "code_interpreter": True}, True, True),
        ]
        for options, search, interpreter in cases:
            with self.subTest(options=options):
                socket = MagicMock(send_str=AsyncMock())
                socket.__aiter__.return_value = [
                    SimpleNamespace(
                        type=WSMsgType.TEXT,
                        data='{}\x1e{"type":2,"item":{"result":{"message":"Hi."}}}\x1e{"type":3}\x1e',
                    )
                ]
                session = Mock(ws_connect=Mock(return_value=MagicMock()))
                session.ws_connect.return_value.__aenter__.return_value = socket
                client = CopilotClient(session, AsyncMock(return_value="unused"))
                with patch(
                    "microsoft_365_copilot.client.account_claims",
                    return_value=("account", "tenant"),
                ):
                    self.assertEqual(
                        await client.complete(model, "Hi", **options), "Hi."
                    )
                params = session.ws_connect.call_args.kwargs["params"]
                variants = params["variants"].split(",")
                self.assertEqual("feature.EnableWebSearch" in variants, search)
                self.assertEqual(
                    "feature.EnableCodeInterpreter" in variants, interpreter
                )
                chat = socket.send_str.await_args_list[1].args[0].split("\x1e")[0]
                argument = json.loads(chat)["arguments"][0]
                self.assertEqual("plugins" in argument, search)
                allowed = argument["allowedMessageTypes"]
                self.assertEqual("InternalSearchQuery" in allowed, search)
                self.assertEqual("GeneratedCode" in allowed, interpreter)

    async def test_opt_in_tool_check_only_touches_the_selected_model(self):
        catalog = self.catalog
        catalog.routes = self.routes
        flow = CopilotAgentFlow()
        flow.hass = Mock()
        flow.hass.async_create_background_task.side_effect = lambda coro, name: (
            asyncio.create_task(coro)
        )
        flow._get_entry = Mock(return_value=self.entry)
        flow._get_reconfigure_subentry = Mock(
            return_value=SimpleNamespace(title="Agent", data={"model": "m365/quick"})
        )
        form = await flow.async_step_reconfigure()
        self.assertEqual(form["step_id"], "reconfigure")
        catalog.client.complete.assert_not_awaited()
        catalog.client.complete.return_value = (
            '```ha_tool\n{"name":"intent__HassGetState",'
            '"arguments":{"name":"Demo Thermometer"}}\n```'
        )
        progress = await flow.async_step_reconfigure(
            {"model": "m365/quick", "check_tool": True}
        )
        self.assertEqual(progress["step_id"], "check_tool")
        await flow.tool_check
        self.assertEqual(
            (await flow.async_step_check_tool())["step_id"], "tool_check_result"
        )
        outcome = await flow.async_step_tool_check_result()
        self.assertEqual(outcome["reason"], "tool_check_passed")
        catalog.client.complete.assert_awaited_once()
        self.assertIs(
            catalog.client.complete.await_args.args[0], self.routes["m365/quick"]
        )
        self.assertFalse(catalog.client.complete.await_args.kwargs)
        catalog.client.probe.assert_not_awaited()
        self.assertEqual(catalog.verified, set())

    async def test_diagnostics_uses_an_allowlist(self):
        self.entry.data["oauth"] = "secret refresh token"
        self.entry.subentries["my private id"] = SimpleNamespace(
            subentry_type="conversation",
            title="private title",
            data={"model": "m365/quick", "instructions": "private instructions"},
        )
        self.catalog.record_error("daily_quota")
        diagnostics = await async_get_config_entry_diagnostics(Mock(), self.entry)
        self.assertEqual(diagnostics["agents"][0]["model"], "m365/quick")
        self.assertTrue(diagnostics["agents"][0]["uses_custom_instructions"])
        self.assertEqual(diagnostics["recent_errors"][0]["category"], "daily_quota")
        self.assertNotIn("secret", json.dumps(diagnostics))
        self.assertNotIn("private", json.dumps(diagnostics))


if __name__ == "__main__":
    unittest.main()
