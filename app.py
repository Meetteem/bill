"""
Bill of Entry PDF Extractor - Streamlit Web App
A simple web interface to extract structured data from Indian Customs Bills of Entry PDFs
"""

import streamlit as st
import os
import tempfile
from pdfexcel import extract_all_data, extract_key_value_pairs, extract_items_from_text, write_to_excel

# Configure page
st.set_page_config(
    page_title="Bill of Entry PDF Extractor",
    page_icon="📄",
    layout="wide"
)

# Custom CSS
st.markdown("""
<style>
    .main-header {
        background-color: #2c3e50;
        color: white;
        padding: 20px;
        border-radius: 10px;
        margin-bottom: 30px;
    }
    .stButton>button {
        width: 100%;
        background-color: #27ae60;
        color: white;
        font-weight: bold;
        padding: 10px;
    }
    .stButton>button:hover {
        background-color: #229954;
    }
</style>
""", unsafe_allow_html=True)

def main():
    # Header
    st.markdown("""
    <div class="main-header">
        <h1>📄 Bill of Entry PDF Extractor</h1>
    </div>
    """, unsafe_allow_html=True)

    # Create tabs
    tab1, tab2 = st.tabs(["🏠 Home", "📖 How to Use"])

    with tab1:
        # Header image selection
        st.markdown("### ⚙️ Settings")
        header_image = st.selectbox(
            "Select Header Image",
            options=["image.png", "img2.jpg"],
            index=0,
            help="Choose which header image to use in the Excel output"
        )

        # Simple file uploader
        uploaded_file = st.file_uploader(
            "Choose a PDF file",
            type=['pdf'],
            help="Select a Bill of Entry PDF from Indian Customs"
        )

        if uploaded_file is not None:
            # Show file info
            st.info(f"📄 **{uploaded_file.name}** ({(uploaded_file.size / 1024):.2f} KB)")

            # Extract button
            if st.button("🚀 Extract Data", use_container_width=True):
                # Create progress bar
                progress_bar = st.progress(0)
                status_text = st.empty()

                try:
                    # Save uploaded file to temporary location
                    status_text.info("📥 Processing uploaded file...")
                    progress_bar.progress(10)

                    with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as tmp_file:
                        tmp_file.write(uploaded_file.getvalue())
                        tmp_path = tmp_file.name

                    try:
                        # Extract text and tables
                        status_text.info("📖 Reading PDF pages...")
                        progress_bar.progress(20)
                        text, tables = extract_all_data(tmp_path)

                        # Extract key-value pairs
                        status_text.info("🔑 Extracting key-value pairs...")
                        progress_bar.progress(50)
                        kv_pairs = extract_key_value_pairs(text)

                        # Create output path
                        output_path = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx').name

                        # Write to Excel
                        status_text.info("📊 Writing to Excel...")
                        progress_bar.progress(80)
                        write_to_excel(text, kv_pairs, tables, output_path, header_image=header_image)

                        # Success
                        progress_bar.progress(100)
                        status_text.success("✅ Extraction complete!")

                        # Read the generated file and provide download
                        with open(output_path, 'rb') as f:
                            excel_data = f.read()

                        # Output filename
                        output_filename = os.path.splitext(uploaded_file.name)[0] + "_extracted.xlsx"

                        # Download button
                        st.download_button(
                            label="📥 Download Excel File",
                            data=excel_data,
                            file_name=output_filename,
                            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                            use_container_width=True
                        )

                        # Show summary
                        st.success(f"🎉 Successfully extracted data from **{uploaded_file.name}**")

                        # Cleanup
                        os.unlink(tmp_path)
                        os.unlink(output_path)

                    except Exception as e:
                        st.error(f"❌ Extraction failed: {str(e)}")
                        os.unlink(tmp_path)

                except Exception as e:
                    st.error(f"❌ Error: {str(e)}")
                    progress_bar.progress(0)
                    status_text.empty()
        else:
            st.info("👆 Upload a Bill of Entry PDF to get started")

    with tab2:
        st.markdown("""
        ### How to Use

        1. **Upload PDF**: Click "Browse files" and select your Bill of Entry PDF
        2. **Extract**: Click "🚀 Extract Data" button
        3. **Wait**: Processing will take a few seconds
        4. **Download**: Click "📥 Download Excel File" to save your result

        ---

        ### What Gets Extracted

        **Item Details:**
        - Serial numbers
        - Item names
        - Descriptions
        - Quantities and units
        - Prices

        **Document Information:**
        - Invoice number and date
        - Importer details (name, address, GST)
        - Shipping information
        - Container numbers
        - Port of loading/delivery

        **Calculations:**
        - Total price for each item
        - Grand total (CIF)
        - Total amount in words

        ---

        ### Output Format

        The Excel file includes:
        - Professional formatting
        - Header image
        - Automatic formulas
        - Borders and styling
        - Ready to print/share

        ---

        ### Requirements

        - PDF must be from Indian Customs ICES/I system
        - PDF must be readable (not scanned images)
        - Valid Bill of Entry format
        """)

if __name__ == "__main__":
    main()
