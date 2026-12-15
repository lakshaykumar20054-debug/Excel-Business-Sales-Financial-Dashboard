"""Download the genuine UCI Online Retail dataset.

Source: Chen, D. (2015), UCI Machine Learning Repository,
https://doi.org/10.24432/C5BW33
Licence: CC BY 4.0

Run: python data/download_dataset.py
"""
from pathlib import Path
from urllib.request import urlretrieve

URL = "https://archive.ics.uci.edu/ml/machine-learning-databases/00352/Online%20Retail.xlsx"
DEST = Path(__file__).resolve().parent / "Online Retail.xlsx"

def main():
    DEST.parent.mkdir(parents=True, exist_ok=True)
    if DEST.exists():
        print(f"Dataset already exists: {DEST}")
        return
    print("Downloading UCI Online Retail dataset (~22.6 MB)...")
    urlretrieve(URL, DEST)
    print(f"Downloaded: {DEST} ({DEST.stat().st_size:,} bytes)")

if __name__ == "__main__":
    main()
