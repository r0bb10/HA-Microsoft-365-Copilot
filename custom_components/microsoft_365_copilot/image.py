"""Transfer Copilot image inputs and Microsoft Designer output."""

import base64
import json
from pathlib import Path
from urllib.parse import urlsplit
from uuid import uuid4

from aiohttp import ClientError, ClientSession, ClientTimeout, StreamReader

from .auth import CopilotError

UPLOAD_URL = "https://substrate.office.com/m365Copilot/UploadFile"
ARTIFACT_HOST = "designerapp.officeapps.live.com"
ARTIFACT_PATH = "/designerapp/document.ashx"
MAX_INPUT_SIZE = 8 * 1024 * 1024
MAX_OUTPUT_SIZE = 16 * 1024 * 1024
MAX_ATTACHMENTS = 4
IMAGE_OPTIONS = (
    "cwc_flux_image",
    "cwc_flux_v3",
    "enable_gg_gpt",
    "flux_v3_progress_messages",
    "flux_v3_image_gen_enable_dimensions",
    "flux_v3_image_gen_enable_icon_dimensions",
    "flux_v3_image_gen_enable_story",
    "flux_v3_image_gen_enable_designer_dimensions_meta_prompting_in_system_prompts",
    "flux_v3_image_gen_enable_system_text_with_params",
    "flux_v3_image_gen_enable_non_watermarked_storage",
)
IMAGE_VARIANTS = (
    "feature.enableGenerateGraphicArtOptionsSet",
    "cdximagen",
    "feature.EnableDesignEditorImageGrounding",
    "feature.EnableDesignerEditor",
)
IMAGE_EXTENSIONS = {
    "image/png": "png",
    "image/jpeg": "jpg",
    "image/gif": "gif",
    "image/webp": "webp",
}


def _is_image(data: bytes | bytearray, mime_type: str) -> bool:
    match mime_type:
        case "image/png":
            return data.startswith(b"\x89PNG\r\n\x1a\n")
        case "image/jpeg":
            return data.startswith(b"\xff\xd8\xff")
        case "image/gif":
            return data.startswith((b"GIF87a", b"GIF89a"))
        case "image/webp":
            return data.startswith(b"RIFF") and data[8:12] == b"WEBP"
        case _:
            return False


def read_images(files: list[tuple[Path, str]]) -> list[tuple[str, bytes]]:
    """Read bounded, validated local image inputs off the event loop."""
    if len(files) > MAX_ATTACHMENTS:
        raise CopilotError("too_many_attachments")
    remaining = MAX_INPUT_SIZE
    images = []
    for path, mime_type in files:
        mime_type = mime_type.partition(";")[0].strip().lower()
        if mime_type == "image/jpg":
            mime_type = "image/jpeg"
        if mime_type not in IMAGE_EXTENSIONS:
            raise CopilotError("invalid_attachment")
        try:
            with path.open("rb") as file:
                data = file.read(remaining + 1)
        except OSError:
            raise CopilotError("invalid_attachment") from None
        if len(data) > remaining:
            raise CopilotError("attachments_too_large")
        if not _is_image(data, mime_type):
            raise CopilotError("invalid_attachment")
        remaining -= len(data)
        images.append((mime_type, data))
    return images


async def upload_image(
    session: ClientSession, token: str, thread: str, mime_type: str, data: bytes
) -> dict:
    """Upload a supported image and return its conversation annotation."""
    try:
        async with session.post(
            UPLOAD_URL,
            data=[
                ("scenario", "UploadImage"),
                ("conversationId", thread),
                (
                    "FileBase64",
                    f"data:{mime_type};base64,{base64.b64encode(data).decode('ascii')}",
                ),
                ("optionsSets", "cwcgptvsan"),
                ("optionsSets", "flux_v3_gptv_enable_upload_multi_image_in_turn_wo_ch"),
            ],
            headers={
                "Authorization": f"Bearer {token}",
                "X-Scenario": "OfficeWebIncludedCopilot",
                "X-Variants": "feature.EnableImageSupportInUploadFile",
                "Origin": "https://m365.cloud.microsoft",
                "Referer": "https://m365.cloud.microsoft/",
            },
            timeout=ClientTimeout(total=20),
            allow_redirects=False,
        ) as response:
            if response.status != 200:
                raise CopilotError("image_upload_failed")
            body = json.loads(
                await _read_bounded(response.content, 16 * 1024, "image_upload_failed")
            )
            if (
                not isinstance(body, dict)
                or not isinstance(doc_id := body.get("docId"), str)
                or not doc_id
            ):
                raise CopilotError("image_upload_failed")
    except (ClientError, TimeoutError, ValueError):
        raise CopilotError("image_upload_failed") from None
    extension = IMAGE_EXTENSIONS[mime_type]
    return {
        "id": doc_id,
        "messageAnnotationType": "ImageFile",
        "messageAnnotationMetadata": {
            "@type": "File",
            "annotationType": "File",
            "fileType": extension,
            "fileName": f"image-{uuid4().hex[:8]}.{extension}",
        },
    }


async def download_image(
    session: ClientSession, token: str, url: str
) -> tuple[bytes, str]:
    """Fetch a bounded image only from the known Designer artifact endpoint."""
    try:
        parts = urlsplit(url)
        if (
            parts.scheme != "https"
            or parts.netloc.lower() != ARTIFACT_HOST
            or parts.path.lower() != ARTIFACT_PATH
            or parts.fragment
        ):
            raise CopilotError("invalid_image_url")
        # Rebuild the URL from a fixed origin; only the artifact query is variable.
        async with session.get(
            f"https://{ARTIFACT_HOST}{ARTIFACT_PATH}?{parts.query}",
            headers={"Authorization": f"Bearer {token}"},
            timeout=ClientTimeout(total=20),
            allow_redirects=False,
        ) as response:
            if response.status in (401, 403):
                raise CopilotError("image_access_denied")
            if response.status != 200:
                raise CopilotError("image_download_failed")
            mime_type = response.content_type
            if mime_type not in IMAGE_EXTENSIONS:
                raise CopilotError("invalid_image")
            data = await _read_bounded(
                response.content, MAX_OUTPUT_SIZE, "invalid_image"
            )
    except (ClientError, TimeoutError, ValueError):
        raise CopilotError("image_download_failed") from None
    if not _is_image(data, mime_type):
        raise CopilotError("invalid_image")
    return bytes(data), mime_type


async def _read_bounded(stream: StreamReader, limit: int, error: str) -> bytearray:
    data = bytearray()
    async for chunk in stream.iter_chunked(64 * 1024):
        if len(data) + len(chunk) > limit:
            raise CopilotError(error)
        data.extend(chunk)
    return data
