"""
Product Filler Streamlit App
Takes 3 files as input: Content Master, GS1, and Product List
Performs VLOOKUP-style operations to fill product data based on SKU
"""

import streamlit as st
import pandas as pd
import re
import io
from openpyxl import load_workbook

st.set_page_config(page_title="Product Filler", page_icon="📦", layout="wide")

st.title("📦 Product Filler App")
st.markdown("Upload your files to auto-fill product data using SKU lookup")

# File uploaders
col1, col2, col3 = st.columns(3)

with col1:
    st.subheader("Content Master File")
    content_master_file = st.file_uploader(
        "Upload Content Master Transform (.xlsx)", 
        type=["xlsx"], 
        key="content_master"
    )

with col2:
    st.subheader("GS1 File")
    gs1_file = st.file_uploader(
        "Upload GS1 File (.xlsx or .xlsb)", 
        type=["xlsx", "xlsb"], 
        key="gs1"
    )

with col3:
    st.subheader("Product List File")
    product_list_file = st.file_uploader(
        "Upload Product List (.xlsx or .csv)", 
        type=["xlsx", "csv"], 
        key="product_list"
    )


def load_content_master(file):
    """Load Content Master file (Sheet 1) and return DataFrame with BZ CODE as key."""
    df = pd.read_excel(file, sheet_name=0)
    # Strip whitespace from column names
    df.columns = df.columns.str.strip()
    return df


def load_gs1(file, filename):
    """Load GS1 file (Master) and return DataFrame with Article as key."""
    # Try different header rows since GS1 files often have headers on row 2 or 3
    for header_row in [0, 1, 2, 3]:
        try:
            if filename.endswith('.xlsb'):
                df = pd.read_excel(file, sheet_name='Master', engine='pyxlsb', header=header_row)
            else:
                df = pd.read_excel(file, sheet_name='Master', header=header_row)
            
            # Strip whitespace from column names
            df.columns = df.columns.str.strip()
            
            # Check if we found proper column names (not all "Unnamed")
            unnamed_count = sum(1 for col in df.columns if str(col).startswith('Unnamed'))
            if unnamed_count < len(df.columns) / 2:  # Less than half are unnamed
                return df
            
            # Reset file pointer for next attempt
            file.seek(0)
        except Exception:
            file.seek(0)
            continue
    
    # Fallback - return with header=0
    file.seek(0)
    if filename.endswith('.xlsb'):
        df = pd.read_excel(file, sheet_name='Master', engine='pyxlsb')
    else:
        df = pd.read_excel(file, sheet_name='Master')
    df.columns = df.columns.str.strip()
    return df


def load_product_list(file, filename):
    """Load Product List file and return DataFrame."""
    if filename.endswith('.csv'):
        df = pd.read_csv(file)
    else:
        df = pd.read_excel(file, sheet_name=0)
    # Strip whitespace from column names
    df.columns = df.columns.str.strip()
    return df


def format_size(size_value):
    """Format size to proper title case."""
    if pd.isna(size_value):
        return None
    size_str = str(size_value).strip().title()
    # Handle X-Large to Extra Large
    if size_str.lower() == 'x-large':
        return 'Extra Large'
    return size_str


def format_dimension(dim_value):
    """
    Format dimension: SMALL;(40L X 9W X 26H)cm --> 40L X 9W X 26H cm
    """
    if pd.isna(dim_value):
        return None
    
    dim_str = str(dim_value).strip()
    
    # Remove prefix like "MEDIUM;" if present
    if ';' in dim_str:
        dim_str = dim_str.split(';', 1)[1].strip()
    
    # Case 1: (Dimensions)cm
    match = re.search(r'\((.*?)\)cm', dim_str, re.IGNORECASE)
    if match:
        extracted_dim = match.group(1).strip()
        return f"{extracted_dim} cm"
    
    # Case 2: Dimensions cm or Dimensionscm (no parentheses)
    if dim_str.lower().endswith('cm') and not dim_str.lower().endswith(' cm'):
        return dim_str[:-2] + ' cm'
    
    return dim_str


def get_manufacturer_details(country_value):
    """Get manufacturer details based on country."""
    if pd.isna(country_value):
        return None
    
    country = str(country_value).strip().title()
    
    if country == "India":
        return '<p><strong>Manufactured by: </strong>Bagzone Lifestyles Private Limited 401, Ackruti Star, Oppo. Ackruti Centre Point, Central Road, MIDC, Andheri East, Mumbai-400093.</p>'
    elif country == "China":
        return '<p><strong>Imported & Marketed By: </strong>Bagzone Lifestyles Private Limited 401, Ackruti Star, Oppo. Ackruti Centre Point, Central Road, MIDC, Andheri East, Mumbai-400093.</p>'
    return None


def create_tags(color, size):
    """Create tags: color (lowercase), nano, new-launch, size (lowercase)."""
    tags = []
    
    if not pd.isna(color):
        tags.append(str(color).strip().lower())
    
    tags.append('nano')
    tags.append('new-launch')
    
    if not pd.isna(size):
        tags.append(str(size).strip().lower())
    
    return ', '.join(tags)


def process_files(content_master_df, gs1_df, product_list_df):
    """Process files and fill product data based on SKU lookup."""
    
    # Create lookup dictionaries
    # Content Master lookup by BZ CODE
    cm_lookup = {}
    if 'BZ CODE' in content_master_df.columns:
        for _, row in content_master_df.iterrows():
            bz_code = row.get('BZ CODE')
            if pd.notna(bz_code):
                bz_code = str(bz_code).strip()
                if bz_code not in cm_lookup:
                    cm_lookup[bz_code] = row
    
    # GS1 lookup by Article
    gs1_lookup = {}
    if 'Article' in gs1_df.columns:
        for _, row in gs1_df.iterrows():
            article = row.get('Article')
            if pd.notna(article):
                article = str(article).strip()
                if article not in gs1_lookup:
                    gs1_lookup[article] = row
    
    # Process each row in product list
    result_df = product_list_df.copy()
    
    stats = {
        'total_rows': len(result_df),
        'rows_with_sku': 0,
        'cm_matches': 0,
        'gs1_matches': 0,
        'no_matches': 0
    }
    
    for idx, row in result_df.iterrows():
        sku = row.get('SKU')
        
        if pd.isna(sku) or str(sku).strip() == '':
            continue
        
        sku = str(sku).strip()
        stats['rows_with_sku'] += 1
        
        # Get lookup data
        cm_data = cm_lookup.get(sku)
        gs1_data = gs1_lookup.get(sku)
        
        has_cm = cm_data is not None
        has_gs1 = gs1_data is not None
        
        if has_cm:
            stats['cm_matches'] += 1
        if has_gs1:
            stats['gs1_matches'] += 1
        if not has_cm and not has_gs1:
            stats['no_matches'] += 1
        
        # Helper function to get CM value
        def get_cm(col_name):
            if cm_data is not None and col_name in cm_data.index:
                return cm_data[col_name]
            return None
        
        # Helper function to get GS1 value
        def get_gs1(col_name):
            if gs1_data is not None and col_name in gs1_data.index:
                return gs1_data[col_name]
            return None
        
        # Get Size from GS1 (used multiple times)
        gs1_size = format_size(get_gs1('Size'))
        
        # Get Size from CM as fallback
        cm_size = format_size(get_cm('Size'))
        
        # Use GS1 size if available, otherwise CM size
        final_size = gs1_size if gs1_size else cm_size
        
        # Get Color from CM - check both "Colour" and "Color" spellings
        cm_color = get_cm('Colour') or get_cm('Color')
        if pd.notna(cm_color):
            cm_color = str(cm_color).strip()
        
        # Get Country from GS1
        gs1_country = get_gs1('Country')
        if pd.notna(gs1_country):
            gs1_country = str(gs1_country).strip().title()
        
        # Apply mappings
        # Title --> Title (CM) - Looking for "Final Product Title" or "Title"
        title_val = get_cm('Final Product Title') or get_cm('Title')
        if 'Title' in result_df.columns:
            result_df.at[idx, 'Title'] = title_val
        
        # Body (HTML) --> HTML content (CM) - Looking for "HTML Content" or "HTML content"
        html_val = get_cm('HTML Content') or get_cm('HTML content')
        if 'Body (HTML)' in result_df.columns:
            result_df.at[idx, 'Body (HTML)'] = html_val
        
        # Vendor --> Brand Name (CM)
        if 'Vendor' in result_df.columns:
            vendor_val = get_cm('Brand Name')
            if pd.notna(vendor_val):
                result_df.at[idx, 'Vendor'] = str(vendor_val).strip().title()
        
        # Product Category --> Product Category (CM)
        if 'Product Category' in result_df.columns:
            result_df.at[idx, 'Product Category'] = get_cm('Product Category')
        
        # Type --> Subcategory (CM)
        if 'Type' in result_df.columns:
            result_df.at[idx, 'Type'] = get_cm('Subcategory')
        
        # Tags --> Color (CM), nano, new-launch, Size (GS1)
        if 'Tags' in result_df.columns:
            result_df.at[idx, 'Tags'] = create_tags(cm_color, final_size)
        
        # Published --> TRUE (Text)
        if 'Published' in result_df.columns:
            result_df.at[idx, 'Published'] = 'TRUE'
        
        # Option1 Name --> Color (Text)
        if 'Option1 Name' in result_df.columns:
            result_df.at[idx, 'Option1 Name'] = 'Color'
        
        # Option1 Value --> Color (CM)
        if 'Option1 Value' in result_df.columns:
            if pd.notna(cm_color):
                result_df.at[idx, 'Option1 Value'] = str(cm_color).title()
        
        # Option2 Name --> Size (Text)
        if 'Option2 Name' in result_df.columns:
            result_df.at[idx, 'Option2 Name'] = 'Size'
        
        # Option2 Value --> Size (GS1 Proper format text)
        if 'Option2 Value' in result_df.columns:
            result_df.at[idx, 'Option2 Value'] = final_size
        
        # Variant SKU --> BZ CODE (CM)
        if 'Variant SKU' in result_df.columns:
            result_df.at[idx, 'Variant SKU'] = get_cm('BZ CODE')
        
        # Variant Grams --> 400 (number)
        if 'Variant Grams' in result_df.columns:
            result_df.at[idx, 'Variant Grams'] = 400
        
        # Variant Inventory Tracker --> shopify
        if 'Variant Inventory Tracker' in result_df.columns:
            result_df.at[idx, 'Variant Inventory Tracker'] = 'shopify'
        
        # Variant Inventory Policy --> deny
        if 'Variant Inventory Policy' in result_df.columns:
            result_df.at[idx, 'Variant Inventory Policy'] = 'deny'
        
        # Variant Fulfillment Service --> manual
        if 'Variant Fulfillment Service' in result_df.columns:
            result_df.at[idx, 'Variant Fulfillment Service'] = 'manual'
        
        # Variant Price --> NEW MRP (GS1)
        if 'Variant Price' in result_df.columns:
            result_df.at[idx, 'Variant Price'] = get_gs1('NEW MRP')
        
        # Variant Compare At Price --> OLD MRP (GS1)
        if 'Variant Compare At Price' in result_df.columns:
            result_df.at[idx, 'Variant Compare At Price'] = get_gs1('OLD MRP')
        
        # Variant Requires Shipping --> TRUE
        if 'Variant Requires Shipping' in result_df.columns:
            result_df.at[idx, 'Variant Requires Shipping'] = 'TRUE'
        
        # Variant Taxable --> FALSE
        if 'Variant Taxable' in result_df.columns:
            result_df.at[idx, 'Variant Taxable'] = 'FALSE'
        
        # Variant Barcode --> EAN/UPC (GS1)
        if 'Variant Barcode' in result_df.columns:
            result_df.at[idx, 'Variant Barcode'] = get_gs1('EAN/UPC')
        
        # Gift Card --> FALSE
        if 'Gift Card' in result_df.columns:
            result_df.at[idx, 'Gift Card'] = 'FALSE'
        
        # SEO Description --> Product Description (CM)
        if 'SEO Description' in result_df.columns:
            result_df.at[idx, 'SEO Description'] = get_cm('Product Description')
        
        # Google Shopping / Gender --> Target Gender (CM)
        if 'Google Shopping / Gender' in result_df.columns:
            result_df.at[idx, 'Google Shopping / Gender'] = get_cm('Target Gender')
        
        # Closure Type (product.metafields.custom.closure_type) --> Closure type (CM)
        col_name = 'Closure Type (product.metafields.custom.closure_type)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Closure type')
        
        # Compartments (product.metafields.custom.compartments) --> No. of Compartments (CM)
        col_name = 'Compartments (product.metafields.custom.compartments)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('No. of Compartments')
        
        # External Pockets (product.metafields.custom.external_pockets) --> External Pockets (CM)
        col_name = 'External Pockets (product.metafields.custom.external_pockets)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('External Pockets')
        
        # Internal Pockets (product.metafields.custom.internal_pockets) --> Internal Pockets (CM)
        col_name = 'Internal Pockets (product.metafields.custom.internal_pockets)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Internal Pockets')
        
        # Laptop Compartment (product.metafields.custom.laptop_compartment) --> Laptop Compartment (CM)
        col_name = 'Laptop Compartment (product.metafields.custom.laptop_compartment)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Laptop Compartment')
        
        # Lining Type (product.metafields.custom.lining_type) --> Lining Type (CM)
        col_name = 'Lining Type (product.metafields.custom.lining_type)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Lining Type')
        
        # Material (product.metafields.custom.material) --> Material (CM)
        col_name = 'Material (product.metafields.custom.material)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Material')
        
        # Occasion (product.metafields.custom.occasion) --> Occasion (CM)
        col_name = 'Occasion (product.metafields.custom.occasion)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Occasion')
        
        # Pattern (product.metafields.custom.pattern) --> Pattern (CM)
        col_name = 'Pattern (product.metafields.custom.pattern)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Pattern')
        
        # product category (product.metafields.custom.product_category) --> Subcategory (CM)
        col_name = 'product category (product.metafields.custom.product_category)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Subcategory')
        
        # Quantity (product.metafields.custom.product_qty) --> 1N (text)
        col_name = 'Quantity (product.metafields.custom.product_qty)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = '1N'
        
        # Size (product.metafields.custom.size) --> Size (GS1 proper format text)
        col_name = 'Size (product.metafields.custom.size)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = final_size
        
        # Strap Type (product.metafields.custom.strap_type) --> Strap Type (CM)
        col_name = 'Strap Type (product.metafields.custom.strap_type)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Strap Type')
        
        # Water Resistant (product.metafields.custom.water_resistant) --> Water Resistant (CM)
        col_name = 'Water Resistant (product.metafields.custom.water_resistant)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Water Resistant')
        
        # Care Instruction (product.metafields.my_fields.care_instruction) --> Care Instruction (CM)
        col_name = 'Care Instruction (product.metafields.my_fields.care_instruction)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Care Instruction')
        
        # Country of origin (product.metafields.my_fields.country_of_origin) --> Country (GS1)
        col_name = 'Country of origin (product.metafields.my_fields.country_of_origin)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = gs1_country
        
        # Manufacturer Details (product.metafields.my_fields.manufacturer_details)
        col_name = 'Manufacturer Details (product.metafields.my_fields.manufacturer_details)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_manufacturer_details(gs1_country)
        
        # product deacription (product.metafields.my_fields.product_description) --> Product Description (CM)
        col_name = 'product deacription (product.metafields.my_fields.product_description)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Product Description')
        
        # Dimensions (product.metafields.my_fields.specifications) --> System Dimension (GS1)
        col_name = 'Dimensions (product.metafields.my_fields.specifications)'
        if col_name in result_df.columns:
            dim_val = get_gs1('Dimension') or get_gs1('System Dimension')
            result_df.at[idx, col_name] = format_dimension(dim_val)
        
        # Color (product.metafields.shopify.color-pattern) --> Color (CM)
        col_name = 'Color (product.metafields.shopify.color-pattern)'
        if col_name in result_df.columns:
            if pd.notna(cm_color):
                result_df.at[idx, col_name] = str(cm_color).title()
        
        # Size (product.metafields.shopify.size) --> Size (GS1 Proper format text)
        col_name = 'Size (product.metafields.shopify.size)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = final_size
        
        # Target gender (product.metafields.shopify.target-gender) --> Target Gender (CM)
        col_name = 'Target gender (product.metafields.shopify.target-gender)'
        if col_name in result_df.columns:
            result_df.at[idx, col_name] = get_cm('Target Gender')
        
        # Variant Weight Unit --> kg (text small case)
        if 'Variant Weight Unit' in result_df.columns:
            result_df.at[idx, 'Variant Weight Unit'] = 'kg'
        
        # Status --> draft (text small)
        if 'Status' in result_df.columns:
            result_df.at[idx, 'Status'] = 'draft'
    
    return result_df, stats


# Main processing
if content_master_file and gs1_file and product_list_file:
    try:
        with st.spinner("Loading files..."):
            # Load files
            content_master_df = load_content_master(content_master_file)
            gs1_df = load_gs1(gs1_file, gs1_file.name)
            product_list_df = load_product_list(product_list_file, product_list_file.name)
        
        # Display column info
        st.success("✅ All files loaded successfully!")
        
        with st.expander("📋 View Column Names"):
            col1, col2, col3 = st.columns(3)
            
            with col1:
                st.markdown("**Content Master Columns:**")
                st.write(list(content_master_df.columns))
            
            with col2:
                st.markdown("**GS1 Columns:**")
                st.write(list(gs1_df.columns))
            
            with col3:
                st.markdown("**Product List Columns:**")
                st.write(list(product_list_df.columns))
        
        # Process button
        if st.button("🚀 Process Files", type="primary"):
            with st.spinner("Processing files..."):
                result_df, stats = process_files(content_master_df, gs1_df, product_list_df)
            
            # Display stats
            st.markdown("### 📊 Processing Summary")
            col1, col2, col3, col4, col5 = st.columns(5)
            
            with col1:
                st.metric("Total Rows", stats['total_rows'])
            with col2:
                st.metric("Rows with SKU", stats['rows_with_sku'])
            with col3:
                st.metric("CM Matches", stats['cm_matches'])
            with col4:
                st.metric("GS1 Matches", stats['gs1_matches'])
            with col5:
                st.metric("No Matches", stats['no_matches'])
            
            # Display preview
            st.markdown("### 📝 Preview of Filled Data")
            st.dataframe(result_df.head(10), use_container_width=True)
            
            # Download buttons
            st.markdown("### 📥 Download Results")
            
            col1, col2 = st.columns(2)
            
            with col1:
                # CSV download
                csv_buffer = io.StringIO()
                result_df.to_csv(csv_buffer, index=False)
                csv_data = csv_buffer.getvalue()
                
                st.download_button(
                    label="📄 Download as CSV",
                    data=csv_data,
                    file_name="products_filled.csv",
                    mime="text/csv"
                )
            
            with col2:
                # Excel download
                excel_buffer = io.BytesIO()
                result_df.to_excel(excel_buffer, index=False, engine='openpyxl')
                excel_data = excel_buffer.getvalue()
                
                st.download_button(
                    label="📊 Download as Excel",
                    data=excel_data,
                    file_name="products_filled.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            
            # Store in session state
            st.session_state['result_df'] = result_df
            st.session_state['stats'] = stats
    
    except Exception as e:
        st.error(f"❌ Error processing files: {str(e)}")
        st.exception(e)

else:
    st.info("👆 Please upload all three files to proceed.")
    
    # Show mapping info
    with st.expander("📖 Column Mapping Reference"):
        st.markdown("""
        ### Product List Column Mappings
        
        | Product List Column | Source | Source Column |
        |---------------------|--------|---------------|
        | Title | Content Master | Title |
        | Body (HTML) | Content Master | HTML content |
        | Vendor | Content Master | Brand Name |
        | Product Category | Content Master | Product Category |
        | Type | Content Master | Subcategory |
        | Tags | Combined | Color (CM) + nano + new-launch + Size (GS1) |
        | Published | Fixed | TRUE |
        | Option1 Name | Fixed | Color |
        | Option1 Value | Content Master | Color |
        | Option2 Name | Fixed | Size |
        | Option2 Value | GS1 | Size |
        | Variant SKU | Content Master | BZ CODE |
        | Variant Grams | Fixed | 400 |
        | Variant Price | GS1 | NEW MRP |
        | Variant Compare At Price | GS1 | OLD MRP |
        | Variant Barcode | GS1 | EAN/UPC |
        | SEO Description | Content Master | Product Description |
        | Dimensions | GS1 | System Dimension |
        | Status | Fixed | draft |
        """)

# Footer
st.markdown("---")
st.markdown("Made with ❤️ for Product Management")
