"""Write the .msg fixtures that email-unpack-attachments' unit tests read.

    uv run python generators/generate_email_test_fixtures.py

Writes email-unpack-attachments/tests/fixtures/*.msg in the repo (see _repo.py).
The tests build their .eml inputs inline with the standard library; .msg files
need msg_writer (extract-msg's OLE writer, GPL-3.0), so they're built here.
"""

from __future__ import annotations

from email.message import EmailMessage

from _repo import REPO
from msg_writer import MsgAttachment, MsgEmbedded, MsgMessage, MsgRecipient, MsgReference, msg_bytes

OUT = REPO / "email-unpack-attachments" / "tests" / "fixtures"
PDF = b"%PDF-1.4 fake pdf"
PNG = b"\x89PNG\r\n\x1a\nfake"
OUTLOOK_RTF = r"{\rtf1\ansi\ansicpg1252\fromtext \deff0{\fonttbl{\f0\fswiss Arial;}}\pard\plain Hello from RTF only.\par}"


def eml(subject: str, attachments=()) -> bytes:
    """Same shape as the tests' _eml() helper."""
    m = EmailMessage()
    m["From"] = "Ann Adjuster <ann@example.com>"
    m["To"] = "Bob <bob@example.com>"
    m["Cc"] = "cat@example.com"
    m["Subject"] = subject
    m["Date"] = "Wed, 04 Mar 2026 10:00:00 +0000"
    m["Message-ID"] = f"<{subject.replace(' ', '-')}@example.com>"
    m.set_content("Please see attached.")
    for name, data, maintype, subtype in attachments:
        m.add_attachment(data, maintype=maintype, subtype=subtype, filename=name)
    return m.as_bytes()


def main() -> None:
    inner = MsgMessage(subject="Inner", sender_name="B", sender_email="b@x.com", body="inner",
                       attachments=[MsgAttachment("deep.pdf", PDF, "application/pdf")])
    inner_eml = eml("Inner", [("deep.pdf", PDF, "application", "pdf")])
    level1 = MsgMessage(subject="Level 1", sender_name="B", sender_email="b@x.com", rtf=OUTLOOK_RTF,
                        attachments=[MsgAttachment("Level 2.eml", eml("Level 2", [("deep.pdf", PDF, "application", "pdf")]),
                                                   "message/rfc822")])
    signed_mime = (
        b'Content-Type: multipart/signed; protocol="application/pkcs7-signature"; micalg=sha-256; boundary="SIG"\r\n'
        b"\r\n--SIG\r\n"
        b'Content-Type: multipart/mixed; boundary="MIX"\r\n\r\n'
        b"--MIX\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nSigned body.\r\n"
        b"--MIX\r\nContent-Type: application/pdf\r\nContent-Disposition: attachment; filename=signed.pdf\r\n"
        b"Content-Transfer-Encoding: base64\r\n\r\nJVBERi0xLjQgZmFrZSBwZGY=\r\n--MIX--\r\n"
        b"\r\n--SIG\r\n"
        b"Content-Type: application/pkcs7-signature; name=smime.p7s\r\n"
        b"Content-Disposition: attachment; filename=smime.p7s\r\nContent-Transfer-Encoding: base64\r\n\r\n"
        b"MIAGCSqGSIb3DQEHAqCAMIACAQE=\r\n--SIG--\r\n"
    )
    fixtures = {
        "plain.msg": MsgMessage(subject="p", sender_name="A", sender_email="a@x.com", body="plain body"),
        "html.msg": MsgMessage(subject="h", sender_name="A", sender_email="a@x.com", html="<p>html body</p>"),
        "rtf.msg": MsgMessage(subject="r", sender_name="A", sender_email="a@x.com", rtf=OUTLOOK_RTF),
        "rtf_no_font_table.msg": MsgMessage(subject="r", sender_name="A", sender_email="a@x.com",
                                            rtf=r"{\rtf1\ansi hi \b there\b0\par}"),
        "headers_inline.msg": MsgMessage(
            subject="Claim", sender_name="Ann", sender_email="ann@example.com",
            recipients=[MsgRecipient("Bob", "bob@example.com"), MsgRecipient("Cat", "cat@example.com", "cc")],
            html="<p>x <img src='cid:sig1'></p>", message_id="<m1@example.com>",
            attachments=[MsgAttachment("sig.png", PNG, "image/png", content_id="sig1", inline=True)]),
        "inner.msg": inner,
        "outer_with_msg.msg": MsgMessage(subject="Outer", sender_name="A", sender_email="a@x.com", body="outer",
                                         attachments=[MsgEmbedded(inner)]),
        "outer_with_eml.msg": MsgMessage(subject="Outer", sender_name="A", sender_email="a@x.com", body="outer",
                                         attachments=[MsgAttachment("Inner.eml", inner_eml, "message/rfc822")]),
        "smime_encrypted.msg": MsgMessage(subject="Secret", sender_name="A", sender_email="a@x.com",
                                          message_class="IPM.Note.SMIME",
                                          attachments=[MsgAttachment("smime.p7m", b"0\x80opaque", "application/pkcs7-mime")]),
        "smime_signed.msg": MsgMessage(subject="Signed", sender_name="A", sender_email="a@x.com",
                                       message_class="IPM.Note.SMIME.MultipartSigned",
                                       attachments=[MsgAttachment("smime.p7m", signed_mime, "multipart/signed")]),
        "by_reference.msg": MsgMessage(subject="Link", sender_name="A", sender_email="a@x.com", body="See the link.",
                                       attachments=[MsgReference("claim_photos.zip", "application/zip")]),
        "appointment.msg": MsgMessage(subject="Inspection visit", sender_name="A", sender_email="a@x.com",
                                      body="Inspection at 10am.", message_class="IPM.Appointment"),
        "chain.msg": MsgMessage(subject="Level 0", sender_name="A", sender_email="a@x.com", body="top",
                                attachments=[MsgEmbedded(level1)]),
    }
    OUT.mkdir(parents=True, exist_ok=True)
    for name, message in fixtures.items():
        (OUT / name).write_bytes(msg_bytes(message))
    print(f"wrote {len(fixtures)} fixtures to {OUT.relative_to(REPO)}")


if __name__ == "__main__":
    main()
