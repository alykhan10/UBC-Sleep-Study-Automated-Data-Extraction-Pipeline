import json
import logging
from pathlib import Path
from extraction.table_extractor import build_converter, extract_tables_from_pdf
from schemas.excel_exporter import export_papers_to_excel

PROJECT_DIR = Path(__file__).resolve().parent
INPUT_DIR = PROJECT_DIR / "data" / "input"
OUTPUT_DIR = PROJECT_DIR / "data" / "output" / "extracted_tables"
EXCEL_OUTPUT_PATH = PROJECT_DIR / "data" / "output" / "SleepStudies_Extracted.xlsx"
LOG_DIR = PROJECT_DIR / "logs"

OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
LOG_DIR.mkdir(parents=True, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_DIR / "extraction.log", encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
logger = logging.getLogger(__name__)


def run_pipeline(
    force_reprocess: bool = False,
    reprocess_papers: set[str] | None = None,
):
    pdf_files = sorted(INPUT_DIR.glob("*.pdf"))
    if not pdf_files:
        logger.warning(f"No PDF files found in {INPUT_DIR}")
        return

    reprocess_papers = reprocess_papers or set()
    logger.info(f"Found {len(pdf_files)} PDFs to process.")
    converter = None
    json_outputs: list[Path] = []

    for pdf_path in pdf_files:
        output_file = OUTPUT_DIR / f"{pdf_path.stem}.json"
        should_reprocess = force_reprocess or (pdf_path.stem in reprocess_papers)

        if output_file.exists() and not should_reprocess:
            logger.info(f"Using cached extraction for {pdf_path.name}.")
            json_outputs.append(output_file)
            continue

        try:
            if converter is None:
                converter = build_converter()

            table_data = extract_tables_from_pdf(pdf_path, converter=converter)

            payload = {
                "metadata": {
                    "paper_id": pdf_path.stem,
                    "title": "",
                    "authors": "",
                    "year": "",
                    "doi": "",
                    "page_count": "",
                },
                "extraction": table_data,
            }

            with open(output_file, "w", encoding="utf-8") as f:
                json.dump(payload, f, indent=2, ensure_ascii=False)

            logger.info(
                f"Saved {output_file.name} ({table_data['table_count']} tables extracted)."
            )
            json_outputs.append(output_file)

        except Exception as e:
            logger.exception(f"Failed to process {pdf_path.name}: {e}")

    if json_outputs:
        excel_file = export_papers_to_excel(json_outputs, EXCEL_OUTPUT_PATH)
        logger.info(f"Excel workbook saved to: {excel_file}")


if __name__ == "__main__":
    run_pipeline(force_reprocess=False, reprocess_papers=set())