import requests
from pathlib import Path

def download_direct(url: str, dest: Path):
    dest.parent.mkdir(parents=True, exist_ok=True)
    with requests.get(url, stream=True) as r:
        r.raise_for_status()
        with open(dest, "wb") as f:
            for chunk in r.iter_content(8192):
                if chunk:
                    f.write(chunk)
    print("Saved:", dest.resolve())

if __name__ == "__main__":
    direct_url = "https://nandusfoods-my.sharepoint.com/personal/nanduspower_nandus_com/_layouts/15/onedrive.aspx?CT=1760437397693&OR=OWA%2DNT%2DMail&CID=42be4141%2Da469%2D2cdf%2D4be7%2Ddf2da91fe702&e=5%3A8df49c4f9ffa49aeabf1427d7e1156ff&sharingv2=true&fromShare=true&at=9&id=%2Fpersonal%2Fnanduspower%5Fnandus%5Fcom%2FDocuments%2FAutomatedSalesReports&FolderCTID=0x01200035E8C2D0892BB74DB9E7EC69C26B6084&view=0"
    download_direct(direct_url, Path("downloads/ItemWiseSalesReport_MTD_November.xlsx"))
