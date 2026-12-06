"""Round-trip tests for scripts/msg_writer.py: every .msg it writes must read back
correctly with extract-msg, the parser the email-unpacking pattern uses."""

from __future__ import annotations

from datetime import datetime, timezone
from email.message import EmailMessage

import extract_msg
import pytest

from msg_writer import MsgAttachment, MsgEmbedded, MsgMessage, MsgRecipient, msg_bytes

# Realistic Outlook RTF-only body: encapsulated plain text with a font table.
OUTLOOK_RTF = r"{\rtf1\ansi\ansicpg1252\fromtext \deff0{\fonttbl{\f0\fswiss Arial;}}\pard\plain Hello from RTF only.\par}"


def _open(message: MsgMessage, tmp_path, name="m.msg"):
    path = tmp_path / name
    path.write_bytes(msg_bytes(message))
    return extract_msg.openMsg(str(path))


def _eml_with_pdf() -> bytes:
    eml = EmailMessage()
    eml["Subject"] = "inner eml"
    eml["From"] = "c@example.com"
    eml["To"] = "d@example.com"
    eml.set_content("eml body")
    eml.add_attachment(b"%PDF-1.4 fake", maintype="application", subtype="pdf", filename="deep.pdf")
    return eml.as_bytes()


def test_headers_and_recipients(tmp_path):
    m = _open(
        MsgMessage(
            subject="Claim CLM-1 update",
            sender_name="Ann Adjuster",
            sender_email="ann@example.com",
            recipients=[MsgRecipient("Bob", "bob@example.com"), MsgRecipient("Cat", "cat@example.com", "cc")],
            date=datetime(2026, 3, 4, 15, 30, tzinfo=timezone.utc),
            body="Hello",
            message_id="<m1@example.com>",
            in_reply_to="<m0@example.com>",
        ),
        tmp_path,
    )
    assert m.subject == "Claim CLM-1 update"
    assert "ann@example.com" in m.sender
    assert "bob@example.com" in m.to
    assert "cat@example.com" in m.cc
    assert m.date == datetime(2026, 3, 4, 15, 30, tzinfo=timezone.utc)
    assert m.messageId == "<m1@example.com>"
    assert m.body.strip() == "Hello"


def test_html_body_and_inline_image(tmp_path):
    m = _open(
        MsgMessage(
            subject="html",
            sender_name="A",
            sender_email="a@example.com",
            html="<p>See <img src='cid:sig1'></p>",
            attachments=[MsgAttachment("sig.png", b"\x89PNG\r\n", "image/png", content_id="sig1", inline=True)],
        ),
        tmp_path,
    )
    assert b"cid:sig1" in m.htmlBody
    (att,) = m.attachments
    assert att.longFilename == "sig.png"
    assert att.cid == "sig1"
    assert att.hidden is True
    assert att.data == b"\x89PNG\r\n"


def test_rtf_only_body(tmp_path):
    m = _open(MsgMessage(subject="rtf", sender_name="A", sender_email="a@example.com", rtf=OUTLOOK_RTF), tmp_path)
    assert m.rtfBody.startswith(b"{\\rtf1")
    assert m.body.strip() == "Hello from RTF only."


def test_rtf_without_font_table_breaks_extract_msg_body(tmp_path):
    """Gotcha the unpacker must handle: extract-msg raises on .body when an
    RTF-only message's RTF has no font table, so it needs its own fallback."""
    m = _open(MsgMessage(subject="bad rtf", sender_name="A", sender_email="a@example.com", rtf=r"{\rtf1\ansi hi}"), tmp_path)
    assert m.rtfBody == b"{\\rtf1\\ansi hi}"
    with pytest.raises(ValueError):
        _ = m.body


def test_three_level_cross_format_nesting(tmp_path):
    """.msg -> embedded .msg -> attached .eml -> PDF."""
    inner = MsgMessage(
        subject="inner msg",
        sender_name="B",
        sender_email="b@example.com",
        rtf=OUTLOOK_RTF,
        attachments=[MsgAttachment("fwd.eml", _eml_with_pdf(), "message/rfc822")],
    )
    outer = MsgMessage(
        subject="outer",
        sender_name="A",
        sender_email="a@example.com",
        body="outer body",
        attachments=[
            MsgAttachment("estimate.xlsx", b"PK\x03\x04", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
            MsgEmbedded(inner),
        ],
    )
    m = _open(outer, tmp_path)
    by_type = {type(a).__name__: a for a in m.attachments}
    assert by_type["Attachment"].longFilename == "estimate.xlsx"
    emb = by_type["EmbeddedMsgAttachment"].data
    assert emb.subject == "inner msg"
    (eml_att,) = emb.attachments
    assert eml_att.longFilename == "fwd.eml"
    assert b"filename=\"deep.pdf\"" in eml_att.data


def test_msg_inside_msg_inside_msg(tmp_path):
    deepest = MsgMessage(subject="level 2", sender_name="C", sender_email="c@example.com", body="deep",
                         attachments=[MsgAttachment("loss.pdf", b"%PDF-1.4 x", "application/pdf")])
    middle = MsgMessage(subject="level 1", sender_name="B", sender_email="b@example.com", body="mid",
                        attachments=[MsgEmbedded(deepest)])
    top = MsgMessage(subject="level 0", sender_name="A", sender_email="a@example.com", body="top",
                     attachments=[MsgEmbedded(middle)])
    m = _open(top, tmp_path)
    level1 = m.attachments[0].data
    level2 = level1.attachments[0].data
    assert (level1.subject, level2.subject) == ("level 1", "level 2")
    assert level2.attachments[0].data == b"%PDF-1.4 x"


def test_large_attachment_outside_mini_stream(tmp_path):
    """Attachments >= 4096 bytes go to regular sectors, not the mini stream."""
    blob = bytes(range(256)) * 64  # 16 KB
    m = _open(MsgMessage(subject="big", sender_name="A", sender_email="a@example.com", body="x",
                         attachments=[MsgAttachment("big.bin", blob)]), tmp_path)
    assert m.attachments[0].data == blob
