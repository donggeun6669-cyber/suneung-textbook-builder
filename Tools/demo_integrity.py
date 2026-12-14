"""Compare two synthetic Word files using the existing workbook checker."""
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from integrity import check_records


def main():
    sentences = [
        "The library opens at nine.",
        "On Saturdays it closes at noon.",
        "Students may borrow three books.",
    ]
    records = [{"NUMBER": 1, "RAW": " ".join(sentences)}]
    with TemporaryDirectory() as folder:
        path = Path(folder) / "sample.docx"
        for label, lines in [("Incomplete", sentences[::2]), ("Restored", sentences)]:
            doc = Document()
            for line in lines:
                doc.add_paragraph(line)
            doc.save(path)
            issues = check_records(path, records)
            if label == "Incomplete":
                if not issues or sentences[1] not in "\n".join(issues):
                    raise RuntimeError("The missing sentence was not detected.")
                print("Incomplete: BLOCKED — missing ‘" + sentences[1] + "’")
            else:
                if issues:
                    raise RuntimeError("\n".join(issues))
                print("Restored: PASS — all three sentences found.")


if __name__ == "__main__":
    main()
