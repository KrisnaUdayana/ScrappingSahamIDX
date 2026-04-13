import requests
import pandas as pd
from bs4 import BeautifulSoup

url = "https://exodus.stockbit.com/findata-view/company/financial"

headers = {
    "Authorization": "Bearer",
    "User-Agent": "Mozilla/5.0",
    "Accept": "application/json"
}

params = {
    "symbol": "BULL",
    "data_type": "1",
    "report_type": "1",
    "statement_type": "1"
}


CONVERT_TO_BILLION = True

print("[1/4] Mengambil data dari Stockbit...")
response = requests.get(url, headers=headers, params=params)
response.raise_for_status()
data = response.json()
print("[2/4] Data berhasil diambil!")

# Parse HTML table dari response
html_report = data["data"]["html_report"]

print("[3/4] Parsing data dari HTML table...")
soup = BeautifulSoup(html_report, "html.parser")
table = soup.find("table")

# Ambil header (periode) - urutkan dari terbaru ke terlama
header_row = table.find("thead").find("tr")
raw_headers = []
for th in header_row.find_all("th")[1:]:  # skip kolom pertama ("In Million")
    raw_headers.append(th.get_text(strip=True))

# Balik urutan: dari terlama->terbaru menjadi terbaru->terlama
raw_headers.reverse()

headers_list = ["In Billion IDR"] + raw_headers

# Ambil data dari setiap row
rows_data = []
for tr in table.find("tbody").find_all("tr"):
    tds = tr.find_all("td")
    if not tds:
        continue

    # Nama akun
    acc_name_span = tds[0].find("span", class_="acc-name")
    if acc_name_span:
        acc_name = acc_name_span.get("data-lang-1-full", "") or acc_name_span.get_text(strip=True)
    else:
        acc_name = tds[0].get_text(strip=True)

    # Nilai per periode
    values = []
    for td in tds[1:]:
        # Prioritas: data-value-idr > data-raw
        idr_val = td.get("data-value-idr", "")
        raw_val = td.get("data-raw", "")

        # Gunakan nilai IDR jika tersedia
        val_str = idr_val if idr_val else raw_val

        if val_str == "-" or val_str == "" or val_str == "0":
            values.append(None)
        else:
            try:
                num = float(val_str)
                if CONVERT_TO_BILLION:
                    # Konversi ke Miliar dan bulatkan (sesuai tampilan Stockbit)
                    num = round(num / 1_000_000_000)
                values.append(num)
            except ValueError:
                values.append(val_str)

    # Balik urutan nilai agar sesuai dengan header (terbaru dulu)
    values.reverse()

    rows_data.append([acc_name] + values)

# Buat DataFrame
max_cols = len(headers_list)
for row in rows_data:
    while len(row) < max_cols:
        row.append(None)
    while len(row) > max_cols:
        row.pop()

df = pd.DataFrame(rows_data, columns=headers_list)

# Simpan ke Excel
output_file = "financial_BULL_v2.xlsx"
df.to_excel(output_file, index=False)

unit = "Miliar IDR" if CONVERT_TO_BILLION else "Rupiah (mentah)"
print("[4/4] Berhasil simpan ke %s" % output_file)
print("      Total %d baris x %d kolom" % (len(df), len(df.columns)))
print("      Format: %s" % unit)
print("      Urutan: Terbaru (kiri) -> Terlama (kanan)")