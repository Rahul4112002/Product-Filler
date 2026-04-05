# Product Filler App

A Streamlit web application that automates product data filling by performing VLOOKUP-style operations across multiple Excel files.

## Features

- 📤 Upload 3 files: Content Master, GS1, and Product List
- 🔍 Automatic SKU-based lookup across files
- 📊 Auto-fills 40+ product columns
- 📥 Download results as CSV or Excel
- 📈 Processing summary with match statistics

## How It Works

1. **Upload Files:**
   - **Content Master** (.xlsx) - Contains product details like Title, Color, Brand, etc.
   - **GS1 File** (.xlsx/.xlsb) - Contains Size, MRP, Barcode, Country, Dimensions
   - **Product List** (.xlsx/.csv) - Template with SKU column to be filled

2. **Processing:**
   - Uses SKU column from Product List to lookup data
   - Matches with BZ CODE in Content Master
   - Matches with Article in GS1 Master Sheet

3. **Download:**
   - Get filled product data as CSV or Excel

## Column Mappings

| Product List Column | Source | Source Column |
|---------------------|--------|---------------|
| Title | Content Master | Title |
| Body (HTML) | Content Master | HTML content |
| Vendor | Content Master | Brand Name |
| Option1 Value | Content Master | Colour |
| Option2 Value | GS1 | Size |
| Variant Price | GS1 | NEW MRP |
| Variant Barcode | GS1 | EAN/UPC |
| Status | Fixed | draft |

*...and 30+ more columns*

## Installation

```bash
pip install -r requirements.txt
```

## Run Locally

```bash
streamlit run product_filler_app.py
```

## Deploy on Streamlit Cloud

1. Push this repo to GitHub
2. Go to [share.streamlit.io](https://share.streamlit.io)
3. Connect your GitHub account
4. Select this repository
5. Set main file: `product_filler_app.py`
6. Click Deploy!

## Requirements

- Python 3.8+
- streamlit
- pandas
- openpyxl
- pyxlsb

## License

MIT License
