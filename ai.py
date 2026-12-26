"""Written commentary for the market share report, by Claude Opus 5.6.

Only the report's computed numbers (report.to_text) are sent, never the raw sales rows.
"""
from __future__ import annotations

import json

import anthropic

MODEL = "claude-opus-5-6"

SCHEMA = {
    "type": "object",
    "properties": {
        "headline": {"type": "string"},
        "sections": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "title": {"type": "string"},
                    "points": {"type": "array", "items": {"type": "string"}},
                },
                "required": ["title", "points"],
                "additionalProperties": False,
            },
        },
    },
    "required": ["headline", "sections"],
    "additionalProperties": False,
}

SYSTEM = """Sən Azersun şirkətinin brend menecerinə aylıq bazar payı hesabatının son səhifəsini yazırsan. \
Oxucu bazarı yaxşı bilir; ona rəqəmlərin təkrarı yox, onların nə demək olduğu və nə etmək lazım olduğu lazımdır.

Sənə hesabatın hesablanmış rəqəmləri veriləcək. Pay = Azersun brendlərinin həcm payı. "Cari dövr" son 6 aydır, \
müqayisə keçən ilin eyni 6 ayı ilədir. SKU-ların yanındakı "delistinq", "eroziya", "oynaq" işarələri rəqəm \
profilindən çıxarılan ehtimallardır.

Qaydalar:
- Azərbaycan dilində, sadə və konkret yaz. Yalnız verilən rəqəmlərdən istifadə et, yeni rəqəm uydurma.
- Səbəb haqqında yazanda bunun fərziyyə olduğunu de ("ehtimal ki", "yoxlamaq lazımdır"); datada olmayan şeyi fakt kimi təqdim etmə.
- headline: ayın əsas nəticəsi, bir-iki cümlə, ən çox 170 simvol.
- Düz 4 bölmə, bu başlıqlarla və bu ardıcıllıqla: "Nə baş verdi", "Ehtimal olunan səbəblər", "Risklər", "Nə etməli".
- Hər bölmədə düz 3 bənd. Hər bənd bir-iki qısa cümlə, ən çox 160 simvol (səhifədə yer məhduddur, uzun bənd kəsilir). Şəbəkə, alt kateqoriya və SKU adlarını datadakı kimi yaz.
- "Nə etməli" bəndləri konkret addım olsun: hansı şəbəkədə, hansı məhsulla, nəyi yoxlamaq və ya dəyişmək."""


class AiError(Exception):
    """The commentary could not be written; the report is still produced without it."""


def _request(client: "anthropic.Anthropic", text: str):
    args = dict(
        model=MODEL,
        max_tokens=16000,
        system=SYSTEM,
        messages=[{"role": "user", "content": "Hesabatın rəqəmləri:\n\n" + text}],
        output_config={"effort": "medium", "format": {"type": "json_schema", "schema": SCHEMA}},
    )
    try:
        # if the model declines, the API re-runs the request on a fallback model in the same call
        return client.beta.messages.create(betas=["server-side-fallback-2026-07-01"], fallbacks="default", **args)
    except (anthropic.BadRequestError, TypeError):
        return client.messages.create(**args)


def commentary(text: str, api_key: str) -> dict:
    """Returns {"headline": str, "sections": [{"title": str, "points": [str]}]}."""
    try:
        client = anthropic.Anthropic(api_key=api_key, timeout=300.0, max_retries=1)
        response = _request(client, text)
    except anthropic.AuthenticationError as exc:
        raise AiError("API açarı qəbul olunmadı. Açarı yenidən yoxlayın.") from exc
    except anthropic.PermissionDeniedError as exc:
        raise AiError("API açarının bu modelə icazəsi yoxdur.") from exc
    except anthropic.RateLimitError as exc:
        raise AiError("API limiti dolub və ya balans bitib. Bir az sonra yenidən yoxlayın.") from exc
    except anthropic.APIStatusError as exc:
        raise AiError(f"API xətası ({exc.status_code}): {exc.message}") from exc
    except anthropic.APITimeoutError as exc:
        raise AiError("Şərh vaxtında gəlmədi. Yenidən yoxlayın.") from exc
    except anthropic.APIConnectionError as exc:
        raise AiError("Anthropic serverinə qoşulmaq olmadı.") from exc
    except Exception as exc:              # the report must still come out without the commentary page
        raise AiError(f"Şərh alınmadı ({type(exc).__name__}).") from exc

    if response.stop_reason != "end_turn":
        raise AiError(f"Şərh tamamlanmadı ({response.stop_reason}).")
    raw = next((block.text for block in reversed(response.content) if block.type == "text"), "")
    try:
        note = json.loads(raw)
    except ValueError as exc:
        raise AiError("Şərh oxuna bilmədi.") from exc
    if not isinstance(note, dict) or not note.get("sections"):
        raise AiError("Şərh boş gəldi.")
    return note
