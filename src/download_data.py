"""Download the public US car sales dataset.

Source: https://raw.githubusercontent.com/ccfd/courses_data/refs/heads/stat1/cars.csv
Mirror of the dataset used in the ccfd statistics course (a US wholesale /
auction car-sales file). No licence is stated in the source repo, so this
script records the exact source URL and does not claim a licence.

The file is ~44 MB / 402,928 rows. It is saved to data/raw/ and is
git-ignored (see .gitignore) so the repo stays light; re-run this script
to re-download it. The cleaned sample used by the Excel report and the
Power BI guide is built from it by src/clean_data.py.
"""
import urllib.request
from pathlib import Path

URL = "https://raw.githubusercontent.com/ccfd/courses_data/refs/heads/stat1/cars.csv"
RAW = Path(__file__).resolve().parents[1] / "data" / "raw" / "us_car_sales.csv"


def main() -> None:
    RAW.parent.mkdir(parents=True, exist_ok=True)
    print(f"Downloading:\n  {URL}\n-> {RAW}")
    urllib.request.urlretrieve(URL, RAW)
    print(f"Saved {RAW.stat().st_size / 1_000_000:.1f} MB")


if __name__ == "__main__":
    main()
