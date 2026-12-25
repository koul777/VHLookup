"""결과 표를 엑셀 시트에 쓴다."""

from __future__ import annotations

from collections.abc import Iterable, Iterator
from contextlib import contextmanager
import io
import os
from pathlib import Path
import tempfile

import pandas as pd


EXCEL_MAX_DATA_ROWS = 1_048_575


def is_source_file(output: str | Path, sources: Iterable[str | Path]) -> bool:
    """저장할 위치가 이번에 읽은 원본 파일인지. 대소문자나 상대 경로가 달라도 같은 파일이면 참이다."""
    output_path = Path(output)
    return output_path.exists() and any(
        Path(source).exists() and os.path.samefile(output_path, source) for source in sources
    )


@contextmanager
def workbook_writer(output_path: str | Path, sources: Iterable[str | Path] = ()) -> Iterator[pd.ExcelWriter]:
    """다 만든 뒤에만 결과 파일을 바꾼다. 도중에 멈추면 앞서 저장한 파일이 그대로 남고, 원본 파일에는 쓰지 않는다."""
    output = Path(output_path)
    if is_source_file(output, sources):
        raise ValueError(f"원본 파일에는 저장하지 않습니다: {output.name}. 결과를 저장할 다른 파일 이름을 지정하세요.")
    output.parent.mkdir(parents=True, exist_ok=True)
    buffer = io.BytesIO()
    writer = pd.ExcelWriter(buffer, engine="openpyxl")
    yield writer
    writer.close()
    draft: Path | None = None
    try:
        handle, name = tempfile.mkstemp(prefix="~$", suffix=".xlsx", dir=output.parent)
        draft = Path(name)
        with os.fdopen(handle, "wb") as file:
            file.write(buffer.getbuffer())
        os.replace(draft, output)
    except PermissionError as exc:
        raise PermissionError(exc.errno, exc.strerror, str(output)) from exc
    finally:
        if draft is not None:
            draft.unlink(missing_ok=True)


def write_frame(writer: pd.ExcelWriter, frame: pd.DataFrame, sheet_name: str) -> None:
    """'==합계=='처럼 등호로 시작하는 글자는 수식이 되지 않게 글자로 쓴다."""

    if len(frame) > EXCEL_MAX_DATA_ROWS:
        raise ValueError(
            f"결과가 {len(frame):,}행이라 엑셀 한 시트({EXCEL_MAX_DATA_ROWS:,}행)에 다 담지 못합니다. 파일을 나눠 실행하세요."
        )
    frame.to_excel(writer, sheet_name=sheet_name, index=False)
    for row in writer.sheets[sheet_name].iter_rows():
        for cell in row:
            if cell.data_type == "f":
                cell.data_type = "s"
                cell.quotePrefix = True
