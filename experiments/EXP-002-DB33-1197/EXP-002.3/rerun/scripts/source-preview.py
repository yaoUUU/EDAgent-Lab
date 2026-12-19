"""Render the selected physical source pages for review."""
import pypdfium2
from prepare import RUN, read_rows


def main():
    out = RUN / "preview/source"
    out.mkdir(exist_ok=True)
    pages = {
        int(part.split(":")[0])
        for row in read_rows(RUN / "samples/fixed.csv")
        for part in row["原稿片段(物理页:零基序号)"].split()
    }
    with pypdfium2.PdfDocument(RUN / "work/source/1197.pdf") as pdf:
        for number in sorted(pages):
            page = pdf[number - 1]
            try:
                with (out / f"{number:03}.png").open("xb") as stream:
                    page.render(scale=1.5).to_pil().save(stream, format="PNG")
            finally:
                page.close()


if __name__ == "__main__":
    main()
