"""Minimal Outlook .msg writer, for generating synthetic test data only.

Builds the MAPI property layout of [MS-OXMSG] (property streams, recipient and
attachment storages, embedded messages) and lets extract-msg's ``OleWriter``
handle the Compound File Binary container (sectors, mini stream, directory
tree). It covers what the email-unpacking tests need:

- plain-text, HTML, or RTF-only bodies
- To/CC recipients
- by-value attachments of any type (including an attached ``.eml`` file)
- embedded Outlook messages (``.msg`` inside ``.msg``), nested to any depth
- inline attachments (``Content-ID`` + hidden flag), e.g. signature images

It is not a general-purpose writer: no named properties, no S/MIME, no
calendar items. Every file it writes is checked by reading it back with
extract-msg in the tests.

    from msg_writer import MsgMessage, MsgRecipient, MsgAttachment, write_msg
    write_msg(MsgMessage(subject="Hi", sender_name="A", sender_email="a@x.com",
                         recipients=[MsgRecipient("B", "b@x.com")], body="Hello"),
              "hello.msg")
"""

from __future__ import annotations

import io
import struct
from dataclasses import dataclass, field
from datetime import datetime, timezone
from email.message import EmailMessage
from email.utils import format_datetime
from pathlib import Path
from typing import Union

import compressed_rtf
from extract_msg.ole_writer import OleWriter

# Property types
PT_LONG = 0x0003
PT_BOOLEAN = 0x000B
PT_OBJECT = 0x000D
PT_UNICODE = 0x001F
PT_SYSTIME = 0x0040
PT_BINARY = 0x0102

# Property flags: readable | writable
_FLAGS = 0x00000006

# Message properties
PR_MESSAGE_CLASS = (0x001A, PT_UNICODE)
PR_SUBJECT = (0x0037, PT_UNICODE)
PR_CLIENT_SUBMIT_TIME = (0x0039, PT_SYSTIME)
PR_SENT_REPRESENTING_NAME = (0x0042, PT_UNICODE)
PR_SENT_REPRESENTING_EMAIL = (0x0065, PT_UNICODE)
PR_TRANSPORT_MESSAGE_HEADERS = (0x007D, PT_UNICODE)
PR_SENDER_NAME = (0x0C1A, PT_UNICODE)
PR_SENDER_EMAIL_ADDRESS = (0x0C1F, PT_UNICODE)
PR_SENDER_ADDRTYPE = (0x0C1E, PT_UNICODE)
PR_DISPLAY_CC = (0x0E03, PT_UNICODE)
PR_DISPLAY_TO = (0x0E04, PT_UNICODE)
PR_MESSAGE_DELIVERY_TIME = (0x0E06, PT_SYSTIME)
PR_MESSAGE_FLAGS = (0x0E07, PT_LONG)
PR_HASATTACH = (0x0E1B, PT_BOOLEAN)
PR_BODY = (0x1000, PT_UNICODE)
PR_RTF_COMPRESSED = (0x1009, PT_BINARY)
PR_HTML = (0x1013, PT_BINARY)
PR_INTERNET_MESSAGE_ID = (0x1035, PT_UNICODE)
PR_IN_REPLY_TO_ID = (0x1042, PT_UNICODE)
PR_STORE_SUPPORT_MASK = (0x340D, PT_LONG)
PR_INTERNET_CPID = (0x3FDE, PT_LONG)

# Recipient properties
PR_RECIPIENT_TYPE = (0x0C15, PT_LONG)
PR_DISPLAY_NAME = (0x3001, PT_UNICODE)
PR_ADDRTYPE = (0x3002, PT_UNICODE)
PR_EMAIL_ADDRESS = (0x3003, PT_UNICODE)
PR_SMTP_ADDRESS = (0x39FE, PT_UNICODE)

# Attachment properties
PR_ATTACH_DATA = (0x3701, PT_BINARY)
PR_ATTACH_DATA_OBJ = (0x3701, PT_OBJECT)
PR_ATTACH_EXTENSION = (0x3703, PT_UNICODE)
PR_ATTACH_FILENAME = (0x3704, PT_UNICODE)
PR_ATTACH_METHOD = (0x3705, PT_LONG)
PR_ATTACH_LONG_FILENAME = (0x3707, PT_UNICODE)
PR_RENDERING_POSITION = (0x370B, PT_LONG)
PR_ATTACH_MIME_TAG = (0x370E, PT_UNICODE)
PR_ATTACH_CONTENT_ID = (0x3712, PT_UNICODE)
PR_ATTACHMENT_HIDDEN = (0x7FFE, PT_BOOLEAN)

ATTACH_BY_VALUE = 1
ATTACH_EMBEDDED_MSG = 5
MAPI_TO, MAPI_CC = 1, 2
MSGFLAG_READ, MSGFLAG_HASATTACH = 0x01, 0x10
STORE_UNICODE_OK = 0x00040000
CP_UTF8 = 65001

_EPOCH_AS_FILETIME = 116444736000000000  # 1970-01-01 in 100 ns ticks since 1601


@dataclass
class MsgRecipient:
    name: str
    email: str
    kind: str = "to"  # "to" or "cc"


@dataclass
class MsgAttachment:
    """A by-value attachment: any bytes, including an .eml file's bytes."""

    filename: str
    data: bytes
    mime_type: str = "application/octet-stream"
    content_id: str | None = None  # set for inline images referenced by cid:
    inline: bool = False


@dataclass
class MsgReference:
    """An attachment stored as a link (PR_ATTACH_METHOD = ATTACH_BY_REFERENCE): no bytes."""

    filename: str
    mime_type: str = "application/octet-stream"


@dataclass
class MsgEmbedded:
    """An embedded Outlook message (.msg inside .msg)."""

    message: "MsgMessage"
    display_name: str | None = None  # defaults to the embedded subject


@dataclass
class MsgMessage:
    subject: str
    sender_name: str
    sender_email: str
    recipients: list[MsgRecipient] = field(default_factory=list)
    date: datetime = field(default_factory=lambda: datetime(2026, 1, 1, tzinfo=timezone.utc))
    body: str | None = None  # plain text body
    html: str | None = None  # HTML body
    rtf: str | None = None  # raw RTF; stored as uncompressed PR_RTF_COMPRESSED
    message_id: str | None = None
    in_reply_to: str | None = None
    attachments: list[Union[MsgAttachment, MsgEmbedded, "MsgReference"]] = field(default_factory=list)
    message_class: str = "IPM.Note"  # e.g. IPM.Note.SMIME, IPM.Note.SMIME.MultipartSigned, IPM.Appointment


def _tag(prop: tuple[int, int]) -> str:
    pid, ptype = prop
    return f"{pid:04X}{ptype:04X}"


def _filetime(dt: datetime) -> int:
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return _EPOCH_AS_FILETIME + int(dt.timestamp() * 10_000_000)


class _PropertyStore:
    """Collects properties for one object (message, recipient, attachment)."""

    def __init__(self) -> None:
        self.entries: list[bytes] = []
        self.streams: dict[str, bytes] = {}

    def add(self, prop: tuple[int, int], value) -> None:
        if value is None:
            return
        pid, ptype = prop
        tag = (pid << 16) | ptype
        if ptype == PT_LONG:
            entry = struct.pack("<IIiI", tag, _FLAGS, int(value), 0)
        elif ptype == PT_BOOLEAN:
            entry = struct.pack("<IIHHI", tag, _FLAGS, 1 if value else 0, 0, 0)
        elif ptype == PT_SYSTIME:
            entry = struct.pack("<IIQ", tag, _FLAGS, _filetime(value))
        elif ptype == PT_UNICODE:
            data = str(value).encode("utf-16-le")
            self.streams[f"__substg1.0_{_tag(prop)}"] = data
            entry = struct.pack("<IIII", tag, _FLAGS, len(data) + 2, 0)
        elif ptype == PT_BINARY:
            data = bytes(value)
            self.streams[f"__substg1.0_{_tag(prop)}"] = data
            entry = struct.pack("<IIII", tag, _FLAGS, len(data), 0)
        elif ptype == PT_OBJECT:
            # Embedded message: the value lives in a storage, not a stream.
            entry = struct.pack("<IIII", tag, _FLAGS, 0xFFFFFFFF, 0x00000001)
        else:
            raise ValueError(f"unsupported property type {ptype:#06x}")
        self.entries.append(entry)

    def properties_stream(self, header: bytes) -> bytes:
        return header + b"".join(self.entries)


def _transport_headers(m: MsgMessage) -> str:
    h = EmailMessage()
    h["From"] = f"{m.sender_name} <{m.sender_email}>"
    to = [r for r in m.recipients if r.kind == "to"]
    cc = [r for r in m.recipients if r.kind == "cc"]
    if to:
        h["To"] = ", ".join(f"{r.name} <{r.email}>" for r in to)
    if cc:
        h["Cc"] = ", ".join(f"{r.name} <{r.email}>" for r in cc)
    h["Subject"] = m.subject
    h["Date"] = format_datetime(m.date if m.date.tzinfo else m.date.replace(tzinfo=timezone.utc))
    if m.message_id:
        h["Message-ID"] = m.message_id
    if m.in_reply_to:
        h["In-Reply-To"] = m.in_reply_to
    h["MIME-Version"] = "1.0"
    return h.as_string()


def _message_entries(m: MsgMessage, top_level: bool) -> dict[str, bytes | None]:
    """Return {relative path: bytes, or None for a storage} for one message."""
    out: dict[str, bytes | None] = {}
    props = _PropertyStore()
    flags = MSGFLAG_READ | (MSGFLAG_HASATTACH if m.attachments else 0)
    props.add(PR_MESSAGE_CLASS, m.message_class)
    props.add(PR_SUBJECT, m.subject)
    props.add(PR_CLIENT_SUBMIT_TIME, m.date)
    props.add(PR_MESSAGE_DELIVERY_TIME, m.date)
    props.add(PR_SENDER_NAME, m.sender_name)
    props.add(PR_SENDER_EMAIL_ADDRESS, m.sender_email)
    props.add(PR_SENDER_ADDRTYPE, "SMTP")
    props.add(PR_SENT_REPRESENTING_NAME, m.sender_name)
    props.add(PR_SENT_REPRESENTING_EMAIL, m.sender_email)
    props.add(PR_DISPLAY_TO, "; ".join(r.name for r in m.recipients if r.kind == "to"))
    props.add(PR_DISPLAY_CC, "; ".join(r.name for r in m.recipients if r.kind == "cc"))
    props.add(PR_MESSAGE_FLAGS, flags)
    props.add(PR_HASATTACH, bool(m.attachments))
    props.add(PR_STORE_SUPPORT_MASK, STORE_UNICODE_OK)
    props.add(PR_INTERNET_CPID, CP_UTF8)
    props.add(PR_INTERNET_MESSAGE_ID, m.message_id)
    props.add(PR_IN_REPLY_TO_ID, m.in_reply_to)
    props.add(PR_TRANSPORT_MESSAGE_HEADERS, _transport_headers(m))
    props.add(PR_BODY, m.body)
    if m.html is not None:
        props.add(PR_HTML, m.html.encode("utf-8"))
    if m.rtf is not None:
        props.add(PR_RTF_COMPRESSED, compressed_rtf.compress(m.rtf.encode("cp1252", "replace"), compressed=False))

    for i, r in enumerate(m.recipients):
        rdir = f"__recip_version1.0_#{i:08X}"
        rp = _PropertyStore()
        rp.add(PR_RECIPIENT_TYPE, MAPI_CC if r.kind == "cc" else MAPI_TO)
        rp.add(PR_DISPLAY_NAME, r.name)
        rp.add(PR_ADDRTYPE, "SMTP")
        rp.add(PR_EMAIL_ADDRESS, r.email)
        rp.add(PR_SMTP_ADDRESS, r.email)
        out[rdir] = None
        out[f"{rdir}/__properties_version1.0"] = rp.properties_stream(b"\x00" * 8)
        out.update({f"{rdir}/{k}": v for k, v in rp.streams.items()})

    for i, a in enumerate(m.attachments):
        adir = f"__attach_version1.0_#{i:08X}"
        ap = _PropertyStore()
        out[adir] = None
        ap.add(PR_RENDERING_POSITION, -1)
        if isinstance(a, MsgEmbedded):
            name = a.display_name or a.message.subject
            ap.add(PR_ATTACH_METHOD, ATTACH_EMBEDDED_MSG)
            ap.add(PR_DISPLAY_NAME, name)
            ap.add(PR_ATTACH_DATA_OBJ, True)
            sub = f"{adir}/__substg1.0_3701000D"
            out[sub] = None
            out.update({f"{sub}/{k}": v for k, v in _message_entries(a.message, top_level=False).items()})
        elif isinstance(a, MsgReference):
            ap.add(PR_ATTACH_METHOD, 2)  # ATTACH_BY_REFERENCE
            ap.add(PR_DISPLAY_NAME, a.filename)
            ap.add(PR_ATTACH_LONG_FILENAME, a.filename)
            ap.add(PR_ATTACH_MIME_TAG, a.mime_type)
        else:
            ext = Path(a.filename).suffix
            ap.add(PR_ATTACH_METHOD, ATTACH_BY_VALUE)
            ap.add(PR_DISPLAY_NAME, a.filename)
            ap.add(PR_ATTACH_FILENAME, a.filename)
            ap.add(PR_ATTACH_LONG_FILENAME, a.filename)
            ap.add(PR_ATTACH_EXTENSION, ext or None)
            ap.add(PR_ATTACH_MIME_TAG, a.mime_type)
            ap.add(PR_ATTACH_CONTENT_ID, a.content_id)
            if a.inline:
                ap.add(PR_ATTACHMENT_HIDDEN, True)
            ap.add(PR_ATTACH_DATA, a.data)
        out[f"{adir}/__properties_version1.0"] = ap.properties_stream(b"\x00" * 8)
        out.update({f"{adir}/{k}": v for k, v in ap.streams.items()})

    n_r, n_a = len(m.recipients), len(m.attachments)
    counts = struct.pack("<IIII", n_r, n_a, n_r, n_a)  # next ids, then counts
    header = b"\x00" * 8 + counts + (b"\x00" * 8 if top_level else b"")
    out["__properties_version1.0"] = props.properties_stream(header)
    out.update(props.streams)

    if top_level:
        out["__nameid_version1.0"] = None
        for s in ("00020102", "00030102", "00040102"):
            out[f"__nameid_version1.0/__substg1.0_{s}"] = b""
    return out


def msg_bytes(message: MsgMessage) -> bytes:
    """Serialize a message to .msg bytes."""
    writer = OleWriter()
    # Storages first, parents before children, so every path's container exists.
    entries = _message_entries(message, top_level=True)
    for path in sorted((p for p, v in entries.items() if v is None), key=lambda p: p.count("/")):
        writer.addEntry(path.split("/"), storage=True)
    for path, data in entries.items():
        if data is not None:
            writer.addEntry(path.split("/"), data=data)
    buf = io.BytesIO()
    writer.write(buf)
    return buf.getvalue()


def write_msg(message: MsgMessage, path: str | Path) -> Path:
    path = Path(path)
    path.write_bytes(msg_bytes(message))
    return path
