"""Exercise the Copilot adapter with real Assist tools and no Microsoft requests."""

import asyncio
import json
import socket
import unittest
from tempfile import TemporaryDirectory
from types import MappingProxyType, SimpleNamespace
from unittest.mock import AsyncMock, patch

from homeassistant import loader
from homeassistant.auth.const import GROUP_ID_ADMIN, GROUP_ID_USER
from homeassistant.bootstrap import async_from_config_dict
from homeassistant.components.conversation import ChatLog, ConversationInput
from homeassistant.components.homeassistant.exposed_entities import async_expose_entity
from homeassistant.config_entries import ConfigSubentry
from homeassistant.core import Context, HomeAssistant
from homeassistant.helpers.intent import IntentResponseType
from microsoft_365_copilot.conversation import CopilotConversation
from microsoft_365_copilot.models import Model


def tool_reply(name, arguments, *, final=False):
    payload = {"name": name, "arguments": arguments}
    if final:
        payload["final"] = True
    return f"```ha_tool\n{json.dumps(payload)}\n```"


class ConversationTests(unittest.IsolatedAsyncioTestCase):
    """Verify tool behavior and thread boundaries with Home Assistant Core."""

    async def asyncSetUp(self):
        config_dir = self.enterContext(TemporaryDirectory())
        self.hass = HomeAssistant(config_dir)
        self.hass.config.skip_pip = True
        loader.async_setup(self.hass)
        with socket.socket() as listener:
            listener.bind(("127.0.0.1", 0))
            port = listener.getsockname()[1]
        config = {
            "conversation": {},
            "http": {"server_host": ["127.0.0.1"], "server_port": port},
            "intent": {},
            "input_boolean": {
                "audit_toggle": {"name": "Audit Toggle", "initial": False}
            },
            "script": {
                "audit_script": {
                    "sequence": [
                        {
                            "action": "input_boolean.turn_on",
                            "target": {"entity_id": "input_boolean.audit_toggle"},
                        }
                    ]
                }
            },
        }
        with patch("homeassistant.bootstrap.DEFAULT_INTEGRATIONS", set()):
            self.assertIsNotNone(await async_from_config_dict(config, self.hass))
        self.assertIn("intent", self.hass.config.top_level_components)
        await self.hass.async_start()
        self.addAsyncCleanup(self.hass.async_stop)
        self.chat = ChatLog(self.hass, "copilot-test")
        routes = {
            "quick": Model("quick", "Quick", "QuickTone"),
            "other": Model("other", "Other", "OtherTone"),
        }
        self.complete = AsyncMock()
        self.catalog = SimpleNamespace(
            auth_revision="test",
            routes=routes,
            selectable=routes,
            client=SimpleNamespace(complete=self.complete),
            record_error=lambda category: self.errors.append(category),
        )
        self.errors = []
        self.entry = SimpleNamespace(runtime_data=self.catalog, subentries={})

    def agent(self, **settings):
        subentry = ConfigSubentry(
            data=MappingProxyType({"model": "quick", **settings}),
            subentry_type="conversation",
            title="Copilot Test",
            unique_id=None,
        )
        self.entry.subentries[subentry.subentry_id] = subentry
        agent = CopilotConversation(self.entry, subentry)
        agent.entity_id = "conversation.copilot_test"
        return agent

    async def turn(self, agent, text, *, user_id=None):
        request = ConversationInput(
            text,
            Context(user_id=user_id),
            self.chat.conversation_id,
            None,
            None,
            "en",
            agent.entity_id,
        )
        return await agent._async_handle_message(request, self.chat)

    async def test_follow_up_and_provider_thread_restart(self):
        agent = self.agent()
        self.complete.return_value = "Which room?"
        result = await self.turn(agent, "Help me")
        self.assertTrue(result.continue_conversation)
        await self.turn(agent, "The office")
        agent.config = {"model": "other"}
        await self.turn(agent, "Keep going")
        first, follow_up, changed_model = [
            call.args for call in self.complete.await_args_list
        ]
        self.assertEqual(follow_up[2:], (first[2], False))
        self.assertNotEqual(first[2], changed_model[2])
        self.assertIs(changed_model[3], True)

    async def test_final_single_action_confirms_without_another_turn(self):
        async_expose_entity(
            self.hass, "conversation", "input_boolean.audit_toggle", True
        )
        self.complete.return_value = tool_reply(
            "intent__HassTurnOn", {"name": "Audit Toggle"}, final=True
        )
        result = await self.turn(
            self.agent(device_control=True), "Turn on Audit Toggle"
        )
        self.complete.assert_awaited_once()
        self.assertEqual(
            self.complete.await_args.kwargs,
            {"web_search": False, "code_interpreter": False},
        )
        self.assertEqual(
            self.hass.states.get("input_boolean.audit_toggle").state,
            "on",
            (result.response.speech, self.complete.await_args.args[1]),
        )
        self.assertIs(result.response.response_type, IntentResponseType.ACTION_DONE)

    async def test_revoked_script_cannot_run_and_is_removed_from_existing_chat(self):
        tool = "script__audit_script"
        agent = self.agent(device_control=True, web_search=True)
        async_expose_entity(self.hass, "conversation", "script.audit_script", True)

        async def revoke_and_request(
            model, prompt, thread, first, *, web_search, code_interpreter
        ):
            self.assertTrue(web_search)
            self.assertFalse(code_interpreter)
            self.assertIn(tool, prompt)
            async_expose_entity(self.hass, "conversation", "script.audit_script", False)
            return tool_reply(tool, {})

        self.complete.side_effect = revoke_and_request
        await self.turn(agent, "Run Audit Script")
        self.assertEqual(
            self.hass.states.get("input_boolean.audit_toggle").state, "off"
        )
        self.complete.assert_awaited_once()

        self.complete.side_effect = None
        self.complete.return_value = tool_reply(tool, {})
        await self.turn(agent, "Run it again")
        self.assertNotIn(tool, self.complete.await_args.args[1])
        self.assertEqual(
            self.hass.states.get("input_boolean.audit_toggle").state, "off"
        )

    async def test_admin_agent_keeps_read_results_and_authorization(self):
        admin = await self.hass.auth.async_create_user(
            "Admin", group_ids=[GROUP_ID_ADMIN]
        )
        member = await self.hass.auth.async_create_user(
            "Member", group_ids=[GROUP_ID_USER]
        )
        agent = self.agent(admin_tools=True)
        self.complete.side_effect = [
            tool_reply(
                "homeassistant__render_template",
                {"template": "{{ 2 + 3 }}"},
                final=True,
            ),
            "Five.",
        ]
        result = await self.turn(agent, "Read this test template.", user_id=admin.id)
        self.assertEqual(result.response.speech["plain"]["speech"], "Five.")
        self.assertIn("Home Assistant tool result", self.complete.await_args.args[1])
        for user_id in (member.id, None):
            result = await self.turn(agent, "Read again.", user_id=user_id)
            self.assertIs(result.response.response_type, IntentResponseType.ERROR)
        self.assertEqual(self.complete.await_count, 2)

    async def test_instructions_go_to_copilot_and_editing_starts_a_new_thread(self):
        agent = self.agent(instructions="Keep replies short.")
        self.complete.return_value = "Here you go."
        await self.turn(agent, "Hello")
        await self.turn(agent, "And then?")
        agent.config = {**agent.config, "instructions": "Reply in French."}
        await self.turn(agent, "Hello again")
        first, follow_up, edited = [call.args for call in self.complete.await_args_list]
        self.assertEqual(first[1], "Keep replies short.\n\nHello")
        self.assertEqual(follow_up[1], "And then?")
        self.assertEqual(edited[1], "Reply in French.\n\nHello again")
        self.assertNotEqual(first[2], edited[2])

    async def test_deadline_includes_tool_follow_up(self):
        async_expose_entity(
            self.hass, "conversation", "input_boolean.audit_toggle", True
        )
        calls = 0

        async def respond(*args, **kwargs):
            nonlocal calls
            calls += 1
            if calls == 1:
                return tool_reply("intent__HassTurnOn", {"name": "Audit Toggle"})
            await asyncio.Future()

        self.complete.side_effect = respond
        with patch("microsoft_365_copilot.conversation.REQUEST_TIMEOUT", 0.1):
            result = await self.turn(self.agent(device_control=True), "Turn it on")
        self.assertEqual(calls, 2)
        self.assertEqual(self.hass.states.get("input_boolean.audit_toggle").state, "on")
        self.assertIs(result.response.response_type, IntentResponseType.ERROR)
        self.assertIn("already happened", result.response.speech["plain"]["speech"])
        self.assertEqual(self.errors, ["request_timeout"])

    async def test_plain_chat_streams_snapshots_and_restores_the_final_text(self):
        chunks = []
        self.chat.delta_listener = lambda log, delta: chunks.append(delta)

        async def answer(*args, **kwargs):
            self.assertEqual(kwargs, {"web_search": False, "code_interpreter": True})
            yield "The cat is awake. It looks", False
            self.assertEqual(chunks[-1], {"content": "The cat is awake."})
            yield "The cat is awake. It looks outside.", True

        self.catalog.client.iter_answer = answer
        result = await self.turn(
            self.agent(streaming=True, code_interpreter=True), "Tell me a story"
        )
        self.assertEqual(chunks[-1], {"content": " It looks outside."})
        self.assertEqual(
            result.response.speech["plain"]["speech"],
            "The cat is awake. It looks outside.",
        )
        self.complete.assert_not_awaited()
        self.assertFalse(
            self.agent(streaming=True, device_control=True).supports_streaming
        )

    async def test_stream_revision_does_not_append_mismatched_text(self):
        chunks = []
        self.chat.delta_listener = lambda log, delta: chunks.append(delta)

        async def answer(*args, **kwargs):
            yield "A draft.", False
            yield "A revised reply.", True

        self.catalog.client.iter_answer = answer
        result = await self.turn(self.agent(streaming=True), "Tell me a story")
        self.assertEqual(chunks[-1], {"content": "A draft."})
        self.assertIs(result.response.response_type, IntentResponseType.ERROR)
        self.assertEqual(self.errors, ["stream_revised"])


if __name__ == "__main__":
    unittest.main()
