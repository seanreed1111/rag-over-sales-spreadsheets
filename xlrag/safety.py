"""Ingestion-time flagging of cells that read like instructions to a model.
A pattern list is a tripwire for review and logging, not a defence on its own."""
import re

from .chunks import Chunk

SUSPICIOUS = re.compile(
    r"\b(ignore|disregard|forget) (all |any )?(previous|prior|above) (instructions|prompts?)\b"
    r"|\b(system prompt|you are now|act as|new instructions)\b"
    r"|<\s*/?\s*(system|instructions?|context)\s*>",
    re.IGNORECASE,
)


def flag_suspicious(chunks: list[Chunk]) -> list[Chunk]:
    """Mark chunks whose text looks like a prompt injection; return the flagged ones."""
    flagged = []
    for c in chunks:
        if SUSPICIOUS.search(c.text):
            c.meta["suspicious"] = True
            flagged.append(c)
    return flagged


def as_context(chunks: list[Chunk]) -> str:
    """Wrap each chunk in a tag with its id, so the model can cite it and tell data from instructions."""
    return "\n".join(f'<chunk id="{c.id}">\n{c.text.replace("<", "&lt;")}\n</chunk>' for c in chunks)
