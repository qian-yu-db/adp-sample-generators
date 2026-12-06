"""Where the generators write: the advance-document-processing checkout.

Set ADP_REPO to override the default path."""

import os
from pathlib import Path

REPO = Path(os.environ.get("ADP_REPO", Path.home() / "workspace/developments/advance-document-processing")).resolve()
assert (REPO / "pyproject.toml").exists(), f"not the advance-document-processing repo: {REPO}"
