"""Core Word document merging logic.

The GUI is intentionally kept separate so this module can also be used from
tests or another Python program.
"""

from __future__ import annotations

import os
import re
import tempfile
import warnings
from pathlib import Path
from typing import Callable, Iterable

from docx import Document

warnings.filterwarnings(
    "ignore",
    message=r"pkg_resources is deprecated as an API.*",
    category=UserWarning,
    module=r"docxcompose\.properties",
)
from docxcompose.composer import Composer


class MergeError(Exception):
    """Raised when a set of documents cannot be merged safely."""


_NUMBER_RUN = re.compile(r"(\d+)")


def natural_sort_key(path: str | Path) -> tuple:
    """Sort key that orders embedded numbers by value rather than by text.

    Plain alphabetical sorting puts "10. Discussion" before "2. Abstract",
    because it compares "1" against "2" one character at a time. This key
    splits a name into text and number runs so numbered chapters land in the
    order a person would expect.
    """
    name = path.name if isinstance(path, Path) else Path(str(path)).name
    parts = _NUMBER_RUN.split(name.casefold())
    # Even positions are text, odd positions are digit runs.
    return tuple(
        (1, int(part), "") if index % 2 else (0, 0, part)
        for index, part in enumerate(parts)
    )


def sort_paths_naturally(paths: Iterable[str | Path]) -> list[Path]:
    """Return the given paths ordered the way a person reads numbered names."""
    return sorted((Path(path) for path in paths), key=natural_sort_key)


def validate_inputs(paths: Iterable[str | Path], output_path: str | Path) -> tuple[list[Path], Path]:
    """Validate and normalize merge paths without changing the filesystem."""
    inputs = [Path(path).expanduser().resolve() for path in paths]
    output = Path(output_path).expanduser().resolve()

    if not inputs:
        raise MergeError("Add at least one Word document before merging.")

    for path in inputs:
        if path.suffix.lower() != ".docx":
            raise MergeError(f"Only .docx files are supported: {path.name}")
        if not path.is_file():
            raise MergeError(f"The file no longer exists: {path}")
        if path.name.startswith("~$"):
            raise MergeError(f"Close Word and remove its temporary file from the list: {path.name}")

    if output.suffix.lower() != ".docx":
        raise MergeError("The output filename must end in .docx.")
    if output in inputs:
        raise MergeError("Choose an output file that is different from every source document.")

    return inputs, output


def merge_documents(
    paths: Iterable[str | Path],
    output_path: str | Path,
    *,
    page_breaks: bool = True,
    progress: Callable[[int, int, Path], None] | None = None,
) -> Path:
    """Merge DOCX files in order and atomically write the result.

    ``docxcompose`` copies related Word package parts (including images, styles
    and numbering) instead of merely concatenating paragraph text. The first
    document supplies the overall page setup, headers and footers. A temporary
    output is used so a failed merge cannot leave a half-written result behind.
    """
    inputs, output = validate_inputs(paths, output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    try:
        master = Document(str(inputs[0]))
        composer = Composer(master)
        if progress:
            progress(1, len(inputs), inputs[0])

        for index, source_path in enumerate(inputs[1:], start=2):
            if page_breaks:
                master.add_page_break()
            composer.append(Document(str(source_path)))
            if progress:
                progress(index, len(inputs), source_path)

        file_descriptor, temporary_name = tempfile.mkstemp(
            prefix=f".{output.stem}-",
            suffix=".docx",
            dir=output.parent,
        )
        os.close(file_descriptor)
        temporary_path = Path(temporary_name)
        try:
            composer.save(str(temporary_path))
            os.replace(temporary_path, output)
        finally:
            temporary_path.unlink(missing_ok=True)
    except MergeError:
        raise
    except Exception as exc:
        raise MergeError(f"Word could not merge these documents: {exc}") from exc

    return output
