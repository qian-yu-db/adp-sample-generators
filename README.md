# Sample-data generators for advance-document-processing

Local only; not part of the advance-document-processing repo. These scripts write the
synthetic sample files (and their expected outputs) into a checkout of that repo, which
commits the files but not the code that made them.

The repo path defaults to `~/workspace/developments/advance-document-processing`; set
`ADP_REPO` to use another checkout.

| Script | Writes | Needs |
|---|---|---|
| `generate_sample_paystubs.py` | `ai-extract-word-level-citation/sample_data/paystub_synth_*.pdf`, `evaluation-harness/sample_data/paystub_ground_truth.csv` | |
| `generate_sample_loan_files.py` | `document-page-classify-extraction/sample_data/` | |
| `generate_sample_insurance_docs.py` | `ai-search-knowledge-base-creation/sample_data/` | |
| `generate_sample_emails.py` | `email-unpack-attachments/sample_data/` (landing + expected manifest) | macOS `say` (voicemail) |
| `generate_email_test_fixtures.py` | `email-unpack-attachments/tests/fixtures/*.msg` | |
| `generate_sample_workbooks.py` | `excel-workbook-processing/sample_data/` | |
| `generate_sample_audio.py` | `audio-transcription/sample_data/` | macOS `say`, `ffmpeg` |

```bash
uv run python generators/generate_sample_emails.py
uv run pytest -q        # msg_writer round-trip tests
```

`msg_writer.py` builds Outlook `.msg` files (using extract-msg's OLE writer, GPL-3.0),
which is why it lives here and not in the repo.

After regenerating, run the repo's secret scan before committing the samples
(`gitleaks detect --no-git --source <dir>`); base64 attachments can match key patterns
by chance.
