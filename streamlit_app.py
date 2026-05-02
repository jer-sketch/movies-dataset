import io
import pdfplumber
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

st.set_page_config(page_title="PDF to Excel Converter", page_icon="📄")
st.title("📄 PDF to Excel Converter")
st.write("Upload a PDF file and convert its text and tables to an Excel file.")

# File upload
uploaded_file = st.file_uploader("Choose a PDF file", type="pdf")

if uploaded_file is not None:
    st.info(f"Processing: {uploaded_file.name}")
    
    try:
        # Extract text and tables from PDF
        all_data = []
        page_count = 0
        
        with pdfplumber.open(uploaded_file) as pdf:
            page_count = len(pdf.pages)
            
            for page_num, page in enumerate(pdf.pages, 1):
                # Add page header
                all_data.append([f"--- PAGE {page_num} ---", ""])
                all_data.append(["", ""])
                
                # Extract text
                text = page.extract_text()
                if text:
                    # Split text into lines and add each line
                    lines = text.split("\n")
                    for line in lines:
                        if line.strip():
                            all_data.append([line, ""])
                
                all_data.append(["", ""])
                
                # Extract tables
                tables = page.extract_tables()
                if tables:
                    for table_idx, table in enumerate(tables, 1):
                        all_data.append([f"[TABLE {table_idx} - PAGE {page_num}]", ""])
                        for row in table:
                            all_data.append(row if row else ["", ""])
                        all_data.append(["", ""])
        
        # Create Excel file
        df = pd.DataFrame(all_data)
        
        # Create BytesIO object to store Excel file
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Extracted Data", index=False, header=False)
            
            # Format the worksheet
            workbook = writer.book
            worksheet = writer.sheets["Extracted Data"]
            
            # Auto-adjust column widths
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width
        
        output.seek(0)
        
        # Display success message and download button
        st.success(f"✅ Successfully extracted data from {page_count} page(s)!")
        st.download_button(
            label="📥 Download Excel File",
            data=output.getvalue(),
            file_name=uploaded_file.name.replace(".pdf", ".xlsx"),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        
        # Display preview
        st.subheader("Preview")
        preview_df = df.head(20)
        st.dataframe(preview_df, use_container_width=True)
        
        if len(df) > 20:
            st.info(f"Showing first 20 rows of {len(df)} total rows.")
    
    except Exception as e:
        st.error(f"Error processing PDF: {str(e)}")

# Display the data as an Altair chart using `st.altair_chart`.
df_chart = pd.melt(
    df_reshaped.reset_index(), id_vars="year", var_name="genre", value_name="gross"
)
chart = (
    alt.Chart(df_chart)
    .mark_line()
    .encode(
        x=alt.X("year:N", title="Year"),
        y=alt.Y("gross:Q", title="Gross earnings ($)"),
        color="genre:N",
    )
    .properties(height=320)
)
st.altair_chart(chart, use_container_width=True)
