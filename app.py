"""
Streamlit UI for CSV to PowerPoint Generator.

Run:
  streamlit run app.py
"""

import json
import tempfile
from pathlib import Path

import openpyxl
import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from pptx import Presentation

from core.models import RunOutputs
from core.pipeline import run_pipeline

# Load environment
load_dotenv()

# Page configuration
st.set_page_config(
    page_title="GPT-5.2 PPT & Excel Generator",
    page_icon="🚀",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Custom CSS
st.markdown(
    """
<style>
    .main-header {
        font-size: 2.5rem;
        font-weight: 700;
        color: #1f77b4;
        margin-bottom: 1rem;
    }
    .sub-header {
        font-size: 1.2rem;
        color: #666;
        margin-bottom: 2rem;
    }
    .success-box {
        padding: 1rem;
        background-color: #d4edda;
        border-left: 4px solid #28a745;
        margin: 1rem 0;
    }
    .error-box {
        padding: 1rem;
        background-color: #f8d7da;
        border-left: 4px solid #dc3545;
        margin: 1rem 0;
    }
    .info-box {
        padding: 1rem;
        background-color: #d1ecf1;
        border-left: 4px solid #17a2b8;
        margin: 1rem 0;
    }
    .slide-preview {
        border: 2px solid #ddd;
        border-radius: 8px;
        padding: 10px;
        margin: 10px 0;
        background: white;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
    }
</style>
""",
    unsafe_allow_html=True,
)


def main():
    """Main Streamlit application."""
    try:
        # Initialize session state
        if "outputs" not in st.session_state:
            st.session_state.outputs = None
        if "generated" not in st.session_state:
            st.session_state.generated = False

        # Header
        st.markdown(
            '<div class="main-header">Spreadsheet to PowerPoint Generator</div>',
            unsafe_allow_html=True,
        )

        # Sidebar configuration
        with st.sidebar:
            api_provider = st.selectbox(
                "API Provider",
                ["OpenAI", "OpenRouter"],
                help="Select which API to use. Make sure the corresponding API key is set in your .env file",
            )

            if api_provider == "OpenAI":
                model = st.selectbox(
                    "AI Model",
                    [
                        "gpt-4o",
                        "gpt-4-turbo",
                        "gpt-4",
                        "gpt-3.5-turbo",
                    ],
                    help="OpenAI models. Requires OPENAI_API_KEY in .env file",
                )
            else:  # OpenRouter
                model = st.selectbox(
                    "AI Model",
                    [
                        "openai/gpt-5.2",
                        "openai/gpt-4-turbo",
                        "openai/gpt-4o",
                        "anthropic/claude-3-opus",
                        "anthropic/claude-3-sonnet",
                    ],
                    help="OpenRouter models. Requires OPENROUTER_API_KEY in .env file",
                )

            with st.expander("Advanced Settings"):
                num_slides = st.slider("Number of Slides", 4, 10, 6)
                num_charts = st.slider("Number of Charts", 3, 6, 4)

        # Main content area
        col1, col2 = st.columns([1, 1])

        with col1:
            st.markdown("### Input")

            uploaded_file = st.file_uploader(
                "Upload CSV",
                type=["csv"],
                help="Upload any CSV file. The app will automatically detect columns and create appropriate charts and slides.",
            )

            use_example = st.checkbox(
                "Use example data (kpis.csv)", value=True if not uploaded_file else False
            )

            csv_path = None
            if uploaded_file or use_example:
                if use_example:
                    csv_path = "kpis.csv"
                    df = pd.read_csv(csv_path)
                else:
                    df = pd.read_csv(uploaded_file)
                    with tempfile.NamedTemporaryFile(
                        delete=False, suffix=".csv", mode="w"
                    ) as f:
                        df.to_csv(f, index=False)
                        csv_path = f.name

                with st.expander("Preview Data", expanded=False):
                    try:
                        st.dataframe(df, width="stretch")
                    except Exception:
                        st.write("**Data Preview:**")
                        st.table(df.head(20))
                        if len(df) > 20:
                            st.caption(f"Showing first 20 of {len(df)} rows")
                    st.caption(f"Rows: {len(df)} | Columns: {len(df.columns)}")
            else:
                st.info("Upload a CSV or use example data to continue")

            goal = st.text_area(
                "Goal",
                value="Create a 6-slide investor update for Apr–Sep 2025. Focus on growth, retention, unit economics, and runway.",
                height=100,
                help="Describe what you want the AI to create",
            )

            generate_btn = st.button(
                "Generate Artifacts", type="primary", use_container_width=True
            )

        with col2:
            st.markdown("### Output")
            status_container = st.empty()
            progress_bar = st.progress(0)

            if not generate_btn:
                status_container.info("Configure settings and click 'Generate Artifacts'")

        # Generate artifacts
        if generate_btn:
            if not csv_path:
                st.error("Please upload a CSV or select 'Use example data'")
                st.stop()

            try:
                status_container.info("Processing... This may take 30-60 seconds")
                progress_bar.progress(10)

                output_dir = Path("out")
                output_dir.mkdir(exist_ok=True)
                progress_bar.progress(20)

                with st.spinner("Generating artifacts..."):
                    outputs: RunOutputs = run_pipeline(
                        csv_path=csv_path,
                        goal=goal,
                        outdir=str(output_dir),
                        model=model,
                        num_slides=num_slides,
                        num_charts=num_charts,
                    )

                st.session_state.outputs = outputs
                st.session_state.generated = True
                progress_bar.progress(100)

            except Exception as e:
                status_container.markdown(
                    f'<div class="error-box"><b>Error:</b> {str(e)}</div>',
                    unsafe_allow_html=True,
                )
                st.exception(e)
                st.session_state.generated = False

        # Display results
        if st.session_state.generated and st.session_state.outputs:
            outputs = st.session_state.outputs

            try:
                if "Error" not in outputs.logs:
                    status_container.markdown(
                        '<div class="success-box"><b>Success!</b> Artifacts generated successfully</div>',
                        unsafe_allow_html=True,
                    )

                    tab1, tab2, tab3, tab4 = st.tabs(
                        ["PowerPoint", "Excel", "JSON Plan", "Logs"]
                    )

                    with tab1:
                        _render_pptx_tab(outputs.pptx_path)

                    with tab2:
                        _render_excel_tab(outputs.xlsx_path)

                    with tab3:
                        _render_json_tab(outputs.plan_path)

                    with tab4:
                        st.markdown("### Generation Logs")
                        st.code(outputs.logs, language="text")
                else:
                    status_container.markdown(
                        f'<div class="error-box"><b>Error occurred</b><br>{outputs.logs}</div>',
                        unsafe_allow_html=True,
                    )

            except Exception as e:
                st.error(f"Error displaying results: {str(e)}")
                st.exception(e)

    except Exception as e:
        st.error(f"Fatal Error: {str(e)}")
        st.exception(e)
        st.info("Try installing dependencies: pip install -r requirements.txt")


def _render_pptx_tab(pptx_path: str):
    """Render PowerPoint tab."""
    st.markdown("### PowerPoint Slides")
    pptx_path = Path(pptx_path)

    if pptx_path.exists():
        try:
            prs = Presentation(str(pptx_path))
            slide_count = len(prs.slides)
        except Exception:
            slide_count = "unknown"

        with open(pptx_path, "rb") as f:
            st.download_button(
                label="Download PowerPoint",
                data=f.read(),
                file_name="investor_update.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True,
                key="pptx_download",
            )

        st.markdown("---")
        col_info1, col_info2 = st.columns(2)
        with col_info1:
            st.metric("Slides", slide_count)
        with col_info2:
            file_size = pptx_path.stat().st_size / 1024  # KB
            st.metric("File Size", f"{file_size:.1f} KB")
    else:
        st.error("PowerPoint file not found")


def _render_excel_tab(xlsx_path: str):
    """Render Excel tab."""
    st.markdown("### Excel Workbook")
    xlsx_path = Path(xlsx_path)

    if xlsx_path.exists():
        with open(xlsx_path, "rb") as f:
            st.download_button(
                label="Download Excel",
                data=f.read(),
                file_name="investor_update.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="xlsx_download",
            )

        wb = openpyxl.load_workbook(xlsx_path)
        st.markdown("#### Data Preview")
        ws = wb["Model"]
        data = []
        headers = [cell.value for cell in ws[1]]
        for row in ws.iter_rows(min_row=2, values_only=True):
            data.append(row)
        df_preview = pd.DataFrame(data, columns=headers)

        try:
            st.dataframe(df_preview.head(10), width="stretch")
        except Exception:
            st.table(df_preview.head(10))

        if len(df_preview) > 10:
            st.caption(f"Showing first 10 of {len(df_preview)} rows")
    else:
        st.error("Excel file not found")


def _render_json_tab(plan_path: str):
    """Render JSON plan tab."""
    st.markdown("### Schema-Locked JSON Plan")
    plan_path = Path(plan_path)

    if plan_path.exists():
        with open(plan_path, "r") as f:
            plan_data = json.load(f)

        st.download_button(
            label="Download JSON",
            data=json.dumps(plan_data, indent=2),
            file_name="plan.json",
            mime="application/json",
            key="json_download",
        )

        st.markdown("---")
        st.json(plan_data)

        col_a, col_b = st.columns(2)
        with col_a:
            st.metric("Charts Generated", len(plan_data.get("charts", [])))
        with col_b:
            st.metric("Slides Generated", len(plan_data.get("slides", [])))
    else:
        st.error("JSON plan not found")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        import sys
        import traceback

        print(f"Fatal error: {e}", file=sys.stderr)
        traceback.print_exc()
