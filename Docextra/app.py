
import streamlit as st

from extractors import extract_document


# ==========================================
# PAGE CONFIGURATION
# ==========================================

st.set_page_config(
    page_title="Smart Document Extractor",
    page_icon="📚",
    layout="wide"
)


# ==========================================
# CUSTOM UI DESIGN
# ==========================================

st.markdown("""
<style>

.main-title {
    text-align: center;
    color: #3B82F6;
    font-size: 36px;
    font-weight: bold;
}

.sub-title {
    text-align: center;
    color: #9CA3AF;
    font-size: 16px;
}

div.stButton > button[kind="primary"] {
    background-color: #2563EB;
    color: white;
    font-weight: bold;
    font-size: 18px;
    height: 50px;
    border-radius: 10px;
    border: none;
}

div.stButton > button[kind="primary"]:hover {
    background-color: #1D4ED8;
    color: white;
}

.result-heading {
    color: #22C55E;
    font-size: 23px;
    font-weight: bold;
}

</style>
""", unsafe_allow_html=True)


# ==========================================
# HEADER
# ==========================================

st.markdown(
    '<div class="main-title">📚 Smart Document Extractor</div>',
    unsafe_allow_html=True
)

st.markdown(
    '<div class="sub-title">'
    'Extract important topics, details and information from documents'
    '</div>',
    unsafe_allow_html=True
)

st.divider()


# ==========================================
# SUPPORTED FORMATS
# ==========================================

with st.expander("📁 Supported Document Formats"):

    st.write(
        "DOCX | PPTX | XLSX | CSV | JSON | HTML"
    )

    st.caption(
        "PDF and TXT files are not supported."
    )


# ==========================================
# FILE UPLOAD
# ==========================================

st.subheader("📤 Upload Your Document")

uploaded_file = st.file_uploader(
    "Choose a document",
    type=[
        "doc", "docx",
        "ppt", "pptx",
        "xlsx",
        "pdf",
        "txt",
        "csv",
        "json",
        "html", "htm"
    ]
)


# ==========================================
# EXTRACTION BUTTON
# ==========================================

if uploaded_file:

    st.info(f"Selected document: {uploaded_file.name}")

    if st.button(
        "🚀 EXTRACT DOCUMENT",
        type="primary",
        use_container_width=True
    ):

        try:

            with st.spinner("Analyzing your document..."):

                result = extract_document(
                    uploaded_file.name,
                    uploaded_file.getvalue()
                )

            if not result["text"].strip():

                st.warning(
                    "No readable content found in this document."
                )

            else:

                st.session_state["extraction_result"] = result

                st.success(
                    "✅ Document extraction completed successfully!"
                )

        except Exception as error:

            st.error(f"Extraction failed: {error}")


# ==========================================
# DISPLAY RESULTS
# ==========================================

if "extraction_result" in st.session_state:

    result = st.session_state["extraction_result"]

    st.divider()

    st.markdown(
        '<div class="result-heading">📊 Extraction Overview</div>',
        unsafe_allow_html=True
    )

    col1, col2, col3 = st.columns(3)

    col1.metric(
        "Document Type",
        result["file_type"]
    )

    col2.metric(
        "Total Words",
        result["total_words"]
    )

    col3.metric(
        "Total Characters",
        result["total_characters"]
    )

    st.divider()

    # ======================================
    # INTERACTIVE OUTPUT TABS
    # ======================================

    tab1, tab2, tab3, tab4 = st.tabs([
        "⭐ Important Topics",
        "📌 Key Details",
        "🔍 Information",
        "📖 Full Content"
    ])

    # ======================================
    # TOPICS
    # ======================================

    with tab1:

        st.subheader("Important Topics")

        for item in result["topics"]:

            st.markdown(
                f"**🔹 {item['topic']}**"
                f" — Frequency: {item['frequency']}"
            )

        if not result["topics"]:
            st.info("No topics identified.")

    # ======================================
    # DETAILS
    # ======================================

    with tab2:

        st.subheader("Important Details")

        for index, detail in enumerate(
            result["details"], start=1
        ):

            st.markdown(
                f"**{index}.** {detail}"
            )

        if not result["details"]:
            st.info("No key details identified.")

    # ======================================
    # INFORMATION
    # ======================================

    with tab3:

        st.subheader("Extracted Information")

        for category, values in result["information"].items():

            st.markdown(f"### {category}")

            if values:

                for value in values:
                    st.markdown(f"- `{value}`")

            else:

                st.caption("No information found.")

    # ======================================
    # FULL CONTENT
    # ======================================

    with tab4:

        st.subheader("Complete Extracted Content")

        st.code(
            result["text"],
            language=None,
            wrap_lines=True
        )

    # ======================================
    # DOWNLOAD
    # ======================================

    st.divider()

    st.subheader("⬇️ Download Results")

    st.download_button(
        label="Download Extracted Content",
        data=result["text"],
        file_name="extracted_content.txt",
        mime="text/plain"
    )

    st.download_button(
        label="Download Extraction Report (JSON)",
        data=__import__("json").dumps(
            result,
            indent=4,
            ensure_ascii=False
        ),
        file_name="extraction_report.json",
        mime="application/json"
    )

else:

    st.info(
        "Upload a supported document and click "
        "'EXTRACT DOCUMENT' to view the results."
    )


# ==========================================
# FOOTER
# ==========================================

st.divider()

st.caption(
    "Smart Document Extractor | Python + Streamlit"
)
