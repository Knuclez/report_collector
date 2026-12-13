"""Entry point: sets up logging, checks the environment and coordinates the run."""

import datetime
import logging
import sys
from pathlib import Path
from typing import NoReturn

from report_collector.errors import EnvironmentCheckError
from report_collector.reader import collect_sales
from report_collector.writer import write_output

DATA_FOLDER = Path("C:/Users/maria/Desktop/reports/crude_data")
OUTPUT_FOLDER = Path("C:/Users/maria/Desktop/reports/normalized_data")
LOG_DIR = Path("./logs")

logger = logging.getLogger(__name__)


def main() -> None:
    # start date and time, without microseconds; shared by the log and the output
    launchtime = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    setup_logging(LOG_DIR, launchtime)

    try:
        out_file = run(DATA_FOLDER, OUTPUT_FOLDER, launchtime)
    except EnvironmentCheckError as e:
        fail(str(e))
    except PermissionError as e:
        fail(f"Can't save output to {e.filename}: file is open or there is no write permission")
    except OSError as e:
        fail(f"Can't save output: {e}")
    else:
        logger.info("Output saved to %s", out_file)
        print(f"Output saved to {out_file}")


def run(data_folder: Path, output_folder: Path, launchtime: str) -> Path:
    """Process data_folder and save the output to output_folder.
    Return the path of the generated Excel file."""
    check_environment(data_folder, output_folder)
    sales, failed_files = collect_sales(data_folder)
    if failed_files:
        print(f"Failed files ({len(failed_files)}): {', '.join(failed_files)}")
    print(f"Total sales collected: {len(sales)}")
    return write_output(sales, output_folder, launchtime)


def setup_logging(log_dir: Path, launchtime: str) -> None:
    log_dir.mkdir(exist_ok=True)
    logging.basicConfig(
        filename=log_dir / f"{launchtime}.log",
        encoding="utf-8",
        level=logging.DEBUG,
        format="%(asctime)s | %(levelname)-8s | %(funcName)-18s | %(message)s",
        datefmt="%H:%M:%S",
    )


def fail(msg: str) -> NoReturn:
    logger.critical(msg)
    print(f"ERROR: {msg}")
    sys.exit(1)


def check_environment(data_folder: Path, output_folder: Path) -> None:
    """Check that the input and output folders are usable.
    Raise EnvironmentCheckError if anything prevents the process from running."""
    if not data_folder.exists():
        raise EnvironmentCheckError(f"Input data folder doesn't exist: {data_folder}")

    if not data_folder.is_dir():
        raise EnvironmentCheckError(f"Input data folder is not a valid dir: {data_folder}")

    if not output_folder.is_dir():
        logger.info("Creating output folder: %s", output_folder)
    try:
        # parents: creates intermediate folders; exist_ok: no error if it already exists.
        # If the path exists but is a file, raises FileExistsError (an OSError).
        output_folder.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        raise EnvironmentCheckError(f"Can't create output folder {output_folder}: {e}") from e


if __name__ == "__main__":
    main()
