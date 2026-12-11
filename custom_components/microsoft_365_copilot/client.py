"""Native Microsoft 365 Copilot SignalR client."""

import asyncio
import json
from collections.abc import AsyncGenerator, Awaitable, Callable, Sequence
from contextlib import aclosing
from datetime import UTC, datetime
from uuid import uuid4

from aiohttp import ClientError, ClientSession, WSMsgType, WSServerHandshakeError

from .auth import CopilotError, MicrosoftAuthError, account_claims
from .image import IMAGE_OPTIONS, IMAGE_VARIANTS, download_image, upload_image
from .models import Model

SEPARATOR = "\x1e"
ENDPOINT = "wss://substrate.office.com/m365Copilot/Chathub"
ORIGIN = "https://m365.cloud.microsoft"
USER_AGENT = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10.15; rv:148.0) "
    "Gecko/20100101 Firefox/148.0"
)
BASE_VARIANTS = (
    "feature.EnableSydneyClientCompliance",
    "feature.EnableStreaming",
)
BASE_MESSAGES = (
    "Chat",
    "Suggestion",
    "Progress",
    "EndOfRequest",
    "Disengaged",
    "RenderCardRequest",
    "ReferencesListComplete",
)
IMAGE_MODEL = Model("designer", "Microsoft Designer", "magic")


class ModelDenied(CopilotError):
    """Microsoft rejected the account's license for this model."""


class CopilotThrottled(CopilotError):
    """Microsoft throttled the account."""


class CopilotDailyQuota(CopilotError):
    """Microsoft rejected the turn because the daily chat quota is exhausted."""


def _frame(record: dict) -> str:
    return json.dumps(record, separators=(",", ":")) + SEPARATOR


def _invocation(
    model: Model,
    text: str,
    thread: str,
    first: bool,
    *,
    web_search: bool = False,
    code_interpreter: bool = False,
    generate_image: bool = False,
    annotations: Sequence[dict] = (),
) -> str:
    now = datetime.now(UTC).isoformat(timespec="milliseconds").replace("+00:00", "Z")
    allowed_messages = list(BASE_MESSAGES)
    if web_search:
        allowed_messages.extend(("InternalSearchQuery", "InternalSearchResult"))
    if code_interpreter:
        allowed_messages.append("GeneratedCode")
    if generate_image:
        allowed_messages.append("GenerateGraphicArt")
    argument = {
        "message": {
            "text": text,
            "author": "user",
            "inputMethod": "Keyboard",
            "messageType": "Chat",
            "locale": "en-US",
            "timestamp": now,
            "messageId": str(uuid4()),
        },
        "tone": model.tone,
        "source": "officeweb",
        "streamingMode": "ConciseWithPadding",
        "isStartOfSession": first,
        "conversationId": thread,
        "allowedMessageTypes": allowed_messages,
        "optionsSets": IMAGE_OPTIONS if generate_image else [],
        "clientInfo": {
            "clientPlatform": "mcmcopilot-web",
            "clientAppName": "Office",
            "clientAppVersion": "1.0.0",
        },
        "traceId": str(uuid4()),
    }
    if web_search:
        argument["plugins"] = [{"Id": "BingWebSearch", "Source": "BuiltIn"}]
    if generate_image:
        argument["threadLevelGptId"] = {}
    if annotations:
        argument["message"]["messageAnnotations"] = annotations
    return _frame(
        {"type": 4, "target": "chat", "invocationId": "0", "arguments": [argument]}
    ) + _frame(
        {
            "type": 1,
            "target": "Metrics",
            "arguments": [
                {
                    "Timestamps": dict.fromkeys(
                        (
                            "ConnectionStart",
                            "UserInputStart",
                            "ConnectionEstablished",
                            "UserInputSubmit",
                        ),
                        now,
                    )
                }
            ],
        }
    )


class _Answer:
    """Assemble answer snapshots and deltas, and reject provider refusals."""

    def __init__(self) -> None:
        self.deltas: list[str] = []
        self.snapshot = ""
        self.final_snapshot = ""
        self.result_text = ""
        self.result: dict = {}
        self.origin: str | None = None
        self.image_url: str | None = None

    def update(self, item: dict, *, final: bool = False) -> None:
        if isinstance(delta := item.get("writeAtCursor"), str):
            self.deltas.append(delta)
        if result := item.get("result"):
            self.result = result
            if final and isinstance(message := result.get("message"), str):
                self.result_text = message
        for message in item.get("messages", []):
            if message.get("author") != "bot":
                continue
            if message.get("messageType") == "Disengaged":
                raise CopilotError("disengaged")
            if message.get("contentType") == "GraphicArt":
                self._capture_image(message)
            if message.get("messageType"):
                continue
            if isinstance(text := message.get("text"), str) and text.strip():
                if final:
                    self.final_snapshot = text
                else:
                    self.snapshot = text
            self.origin = message.get("contentOrigin", self.origin)

    def _capture_image(self, message: dict) -> None:
        progress = message.get("contentGenerationProgressList")
        if not isinstance(progress, list):
            return
        for item in progress:
            if not isinstance(item, dict) or item.get("status") != 2:
                continue
            urls = item.get("ImageReferenceUrls")
            if isinstance(urls, list) and urls and isinstance(urls[0], str) and urls[0]:
                self.image_url = urls[0]
                return

    def check_result(self, error: str | None) -> None:
        code = self.result.get("errorCode")
        status = self.result.get("value")
        if code in {"InvalidCopilotLicense", "PremiumModelUnavailableForLicense"}:
            raise ModelDenied("model_not_licensed")
        if code == "TotalTurnDailyQuotaExhausted":
            raise CopilotDailyQuota("daily_chat_limit")
        if status == "Throttled":
            raise CopilotThrottled("throttled")
        if error or status not in (None, "Success") or self.origin == "BotConnection":
            raise CopilotError("turn_rejected")

    @property
    def text(self) -> str:
        """Return the definitive text if there is any."""
        return (
            self.final_snapshot
            or max(self.snapshot, self.result_text, "".join(self.deltas), key=len)
        ).strip()


class CopilotClient:
    """Send conversation turns to Microsoft directly from Home Assistant."""

    def __init__(
        self,
        session: ClientSession,
        get_access_token: Callable[[], Awaitable[str]],
        *,
        get_artifact_token: Callable[[], Awaitable[str]] | None = None,
    ) -> None:
        """Bind the client to a Microsoft account."""
        self.session = session
        self.get_access_token = get_access_token
        self.get_artifact_token = get_artifact_token

    async def complete(
        self,
        model: Model,
        text: str,
        thread: str | None = None,
        first: bool = True,
        *,
        web_search: bool = False,
        code_interpreter: bool = False,
        attachments: Sequence[tuple[str, bytes]] = (),
    ) -> str:
        """Run one Copilot turn and return its complete text."""
        async with aclosing(
            self.iter_answer(
                model,
                text,
                thread,
                first,
                web_search=web_search,
                code_interpreter=code_interpreter,
                attachments=attachments,
            )
        ) as updates:
            async for answer, final in updates:
                if final:
                    return answer
        raise CopilotError("connection_closed")

    async def iter_answer(
        self,
        model: Model,
        text: str,
        thread: str | None = None,
        first: bool = True,
        *,
        web_search: bool = False,
        code_interpreter: bool = False,
        attachments: Sequence[tuple[str, bytes]] = (),
    ) -> AsyncGenerator[tuple[str, bool]]:
        """Yield answer snapshots and then the definitive answer."""
        async with aclosing(
            self._iter_turn(
                model,
                text,
                thread,
                first,
                web_search=web_search,
                code_interpreter=code_interpreter,
                attachments=attachments,
            )
        ) as updates:
            async for update in updates:
                if isinstance(update, _Answer):
                    if not (text := update.text):
                        raise CopilotError("empty_response")
                    yield text, True
                    return
                yield update, False

    async def generate_image(
        self, prompt: str, *, attachments: Sequence[tuple[str, bytes]] = ()
    ) -> tuple[bytes, str]:
        """Generate one image and retrieve its bytes under the Designer audience."""
        if self.get_artifact_token is None:
            raise CopilotError("image_access_denied")
        # Verify access before spending a generation turn.
        artifact_token = await self.get_artifact_token()
        async with aclosing(
            self._iter_turn(
                IMAGE_MODEL, prompt, generate_image=True, attachments=attachments
            )
        ) as updates:
            async for update in updates:
                if isinstance(update, _Answer):
                    answer = update
                    break
            else:
                raise CopilotError("connection_closed")
        if answer.image_url:
            return await download_image(self.session, artifact_token, answer.image_url)
        status = answer.text.lower().replace("’", "'")
        if any(
            phrase in status
            for phrase in (
                "can't generate any more images",
                "image quota",
                "image generation limit",
            )
        ):
            raise CopilotError("image_quota")
        raise CopilotError("no_image")

    async def _iter_turn(
        self,
        model: Model,
        text: str,
        thread: str | None = None,
        first: bool = True,
        *,
        web_search: bool = False,
        code_interpreter: bool = False,
        generate_image: bool = False,
        attachments: Sequence[tuple[str, bytes]] = (),
    ) -> AsyncGenerator[str | _Answer]:
        token = await self.get_access_token()
        oid, tid = account_claims(token)
        thread = thread or str(uuid4())
        annotations = [
            await upload_image(self.session, token, thread, mime_type, data)
            for mime_type, data in attachments
        ]
        variants = list(BASE_VARIANTS)
        if web_search:
            variants.append("feature.EnableWebSearch")
        if code_interpreter:
            variants.append("feature.EnableCodeInterpreter")
        if generate_image:
            variants.extend(IMAGE_VARIANTS)
        params = {
            "access_token": token,
            "ConversationId": thread,
            "chatsessionid": thread,
            "X-SessionId": thread,
            "clientrequestid": str(uuid4()),
            "source": '"officeweb"',
            "product": "Office",
            "agentHost": "Bizchat.FullScreen",
            "scenario": "OfficeWebPaidCopilot"
            if model.paid
            else "OfficeWebIncludedCopilot",
            "variants": ",".join(variants),
        }
        if model.paid:
            params["licenseType"] = "Premium"
        elif generate_image:
            params["licenseType"] = "Starter"
        headers = {"User-Agent": USER_AGENT, "X-RoutingParameter-SessionKey": thread}
        try:
            async with (
                asyncio.timeout(70),
                self.session.ws_connect(
                    f"{ENDPOINT}/{oid}@{tid}",
                    params=params,
                    headers=headers,
                    origin=ORIGIN,
                ) as socket,
            ):
                await socket.send_str(_frame({"protocol": "json", "version": 1}))
                ready = False
                answer = _Answer()
                async for message in socket:
                    if message.type not in (WSMsgType.TEXT, WSMsgType.BINARY):
                        continue
                    for part in message.data.split(
                        SEPARATOR
                        if message.type == WSMsgType.TEXT
                        else SEPARATOR.encode()
                    ):
                        if not part:
                            continue
                        frame = json.loads(part)
                        if not ready:
                            if frame.get("error"):
                                raise CopilotError("handshake_failed")
                            await socket.send_str(
                                _invocation(
                                    model,
                                    text,
                                    thread,
                                    first,
                                    web_search=web_search,
                                    code_interpreter=code_interpreter,
                                    generate_image=generate_image,
                                    annotations=annotations,
                                )
                            )
                            ready = True
                        kind = frame.get("type")
                        if kind == 1 and frame.get("target") == "update":
                            previous = answer.snapshot
                            for item in frame.get("arguments", []):
                                answer.update(item)
                            if (
                                answer.snapshot != previous
                                and answer.origin != "BotConnection"
                            ):
                                yield answer.snapshot.strip()
                        elif kind == 2:
                            answer.update(frame.get("item") or {}, final=True)
                        elif kind in (3, 7):
                            answer.check_result(frame.get("error"))
                            yield answer
                            return
                        elif kind == 6:
                            await socket.send_str(_frame({"type": 6}))
        except WSServerHandshakeError as err:
            if err.status in {401, 403}:
                raise MicrosoftAuthError("sign_in_required") from None
            raise CopilotError("connection_failed") from None
        except (ClientError, TimeoutError, ValueError):
            raise CopilotError("connection_failed") from None
        raise CopilotError("connection_closed")

    async def probe(self, model: Model) -> None:
        """Require a real answer before listing a model."""
        await self.complete(model, "Reply with just the word OK.")
