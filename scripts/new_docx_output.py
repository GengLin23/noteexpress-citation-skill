"""Publish a complete DOCX without overwriting an existing manuscript."""

import os
import tempfile
from contextlib import contextmanager
from pathlib import Path


@contextmanager
def new_docx_output(destination):
    target = Path(destination).absolute()
    if os.path.lexists(target):
        raise FileExistsError(f"Output already exists. Choose a new .docx path: {target}")

    # A sibling temporary file allows atomic publication on the same volume.
    with tempfile.NamedTemporaryFile(dir=target.parent, prefix='.citation-',
                                     suffix='.docx', delete=False) as stream:
        staged = Path(stream.name)
    try:
        yield staged
        if os.name == 'nt':
            os.rename(staged, target)  # Windows Rename refuses an existing target.
        else:
            os.link(staged, target)  # Atomic create-if-absent on POSIX.
    finally:
        staged.unlink(missing_ok=True)
