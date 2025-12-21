import os
import io
import json
import tempfile
from pathlib import Path

import streamlit as st
import pandas as pd
from pptx import Presentation
from dotenv import load_dotenv

# Import the main pipeline from the new App.py
from App import run_pipeline, RunOutputs

load_dotenv()

# Page config
st.set_page_config(
    page_title="GPT-5.2 Artifacts Generator",
    page_icon="🚀",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS
st.markdown("""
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
""", unsafe_allow_html=True)


# Note: PowerPoint preview removed - users download and view locally
# This provides better experience as embedded charts render properly in native apps


def main():
    # Initialize session state
    if 'outputs' not in st.session_state:
        st.session_state.outputs = None
    if 'generated' not in st.session_state:
        st.session_state.generated = False
    
    # Header
    st.markdown('<div class="main-header">Spreadsheet to PowerPoint Generator</div>', unsafe_allow_html=True)
    # st.markdown(
    #     '<div class="sub-header">Generate publication-ready Excel + PowerPoint from CSV data with schema-locked plans and cell-range citations</div>',
    #     unsafe_allow_html=True
    # )
    
    # Sidebar
    with st.sidebar:
        # st.image("https://img.icons8.com/fluency/96/000000/artificial-intelligence.png", width=80)
        # st.markdown("## Configuration")
        
        # API Key check
        api_key = os.getenv("OPENROUTER_API_KEY")
        # if not api_key:
        #     st.error("OPENROUTER_API_KEY not found in .env")
        #     st.info("Create a `.env` file with your API key from openrouter.ai")
        #     st.stop()
        # else:
        #     st.success("API Key configured")
        
        # st.markdown("---")
        
        # Model selection
        model = st.selectbox(
            "AI Model",
            [
                "openai/gpt-5.2",
                "openai/gpt-4-turbo",
            ],
            help="GPT-5.2 recommended for spreadsheet tasks"
        )
        
        # Advanced settings
        with st.expander("Advanced Settings"):
            num_slides = st.slider("Number of Slides", 4, 10, 6)
            num_charts = st.slider("Number of Charts", 3, 6, 4)
        
    
    # Main content
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.markdown("### Input")
        uploaded_file = st.file_uploader(
            "Upload CSV",
            type=['csv'],
            help="Upload any CSV file. The app will automatically detect columns and create appropriate charts and slides."
        )
        
        # Show example data option
        use_example = st.checkbox("Use example data (kpis.csv)", value=True if not uploaded_file else False)
        
        # Preview CSV
        if uploaded_file or use_example:
            if use_example:
                csv_path = "kpis.csv"
                df = pd.read_csv(csv_path)
            else:
                df = pd.read_csv(uploaded_file)
                # Save to temp file
                with tempfile.NamedTemporaryFile(delete=False, suffix='.csv', mode='w') as f:
                    df.to_csv(f, index=False)
                    csv_path = f.name
            
            with st.expander(" Preview Data", expanded=False):
                try:
                    st.dataframe(df, width='stretch')
                except Exception as e:
                    # Fallback if pyarrow is broken - use table display
                    st.write("**Data Preview:**")
                    st.table(df.head(20))
                    if len(df) > 20:
                        st.caption(f"Showing first 20 of {len(df)} rows")
                st.caption(f"Rows: {len(df)} | Columns: {len(df.columns)}")
        else:
            csv_path = None
            st.info("Upload a CSV or use example data to continue")
        
        # Goal input
        goal = st.text_area(
            "Goal",
            value="Create a 6-slide investor update for Apr–Sep 2025. Focus on growth, retention, unit economics, and runway.",
            height=100,
            help="Describe what you want the AI to create"
        )
        
        # Generate button
        generate_btn = st.button("Generate Artifacts", type="primary", use_container_width=True)
    
    with col2:
        st.markdown("### Output")
        
        # Status placeholder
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
            # Show progress
            status_container.info("Processing... This may take 30-60 seconds")
            progress_bar.progress(10)
            
            # Create output directory
            output_dir = Path("out")
            output_dir.mkdir(exist_ok=True)
            
            progress_bar.progress(20)
            # status_container.info("Building Excel workbook...")
            
            # Run pipeline
            with st.spinner("Generating artifacts..."):
                outputs: RunOutputs = run_pipeline(
                    csv_path=csv_path,
                    goal=goal,
                    outdir=str(output_dir),
                    model=model,
                    num_slides=num_slides,
                    num_charts=num_charts
                )
            
            # Store in session state
            st.session_state.outputs = outputs
            st.session_state.generated = True
            
            progress_bar.progress(100)
            
        except Exception as e:
            status_container.markdown(
                f'<div class="error-box"> <b>Error:</b> {str(e)}</div>',
                unsafe_allow_html=True
            )
            st.exception(e)
            st.session_state.generated = False
    
    # Display outputs if available (persists across download clicks)
    if st.session_state.generated and st.session_state.outputs:
        outputs = st.session_state.outputs
        
        try:
            # Show success
            if "Error" not in outputs.logs:
                status_container.markdown(
                    '<div class="success-box"><b>Success!</b> Artifacts generated successfully</div>',
                    unsafe_allow_html=True
                )
                
                # Create tabs for output
                tab1, tab2, tab3, tab4 = st.tabs(["PowerPoint", "Excel", "JSON Plan", "Logs"])
                
                with tab1:
                    st.markdown("### PowerPoint Slides")
                    
                    # Load and preview PowerPoint
                    pptx_path = Path(outputs.pptx_path)
                    
                    if pptx_path.exists():
                        # Get slide count
                        try:
                            prs = Presentation(str(pptx_path))
                            slide_count = len(prs.slides)
                        except:
                            slide_count = "unknown"
                        
                        # Download button
                        with open(pptx_path, "rb") as f:
                            st.download_button(
                                label="Download PowerPoint",
                                data=f.read(),
                                file_name="investor_update.pptx",
                                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                                width='stretch',
                                key="pptx_download"
                            )
                        
                        st.markdown("---")
                        
                        # Info about the presentation
                        # st.success(f"PowerPoint generated successfully!")
                        
                        col_info1, col_info2 = st.columns(2)
                        with col_info1:
                            st.metric("Slides", slide_count)
                        with col_info2:
                            file_size = pptx_path.stat().st_size / 1024  # KB
                            st.metric("File Size", f"{file_size:.1f} KB")
                    else:
                        st.error("PowerPoint file not found")
                
                with tab2:
                    st.markdown("### Excel Workbook")
                    
                    xlsx_path = Path(outputs.xlsx_path)
                    
                    if xlsx_path.exists():
                        # Download button
                        with open(xlsx_path, "rb") as f:
                            st.download_button(
                                label="Download Excel",
                                data=f.read(),
                                file_name="investor_update.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                width='stretch',
                                key="xlsx_download"
                            )
                        
                        # st.markdown("---")
                        
                        # Show info about sheets
                        # st.markdown("#### Workbook Structure")
                        # st.markdown("""
                        # - **Raw Sheet**: Original CSV data
                        # - **Model Sheet**: Derived metrics with Excel formulas
                        #   - `net_new_mrr = new_mrr - churned_mrr`
                        #   - `gross_margin = (new_mrr - cogs) / new_mrr`
                        #   - `burn = opex - (new_mrr - cogs)`
                        #   - `runway_months = cash_balance / burn`
                        # - **Charts Sheet**: 4-6 charts linked to Model data
                        # """)
                        
                        # Preview data
                        import openpyxl
                        wb = openpyxl.load_workbook(xlsx_path)
                        
                        st.markdown("#### Data Preview")
                        ws = wb["Model"]
                        
                        # Convert to DataFrame for display
                        data = []
                        headers = [cell.value for cell in ws[1]]
                        for row in ws.iter_rows(min_row=2, values_only=True):
                            data.append(row)
                        
                        df_preview = pd.DataFrame(data, columns=headers)
                        try:
                            st.dataframe(df_preview.head(10), width='stretch')
                        except Exception:
                            # Fallback if pyarrow is broken
                            st.table(df_preview.head(10))
                        
                        if len(df_preview) > 10:
                            st.caption(f"Showing first 10 of {len(df_preview)} rows")
                    else:
                        st.error("Excel file not found")
                
                with tab3:
                    st.markdown("### Schema-Locked JSON Plan")
                    
                    plan_path = Path(outputs.plan_path)
                    
                    if plan_path.exists():
                        with open(plan_path, "r") as f:
                            plan_data = json.load(f)
                        
                        # Download button
                        st.download_button(
                            label="Download JSON",
                            data=json.dumps(plan_data, indent=2),
                            file_name="plan.json",
                            mime="application/json",
                            key="json_download"
                        )
                        
                        st.markdown("---")
                        
                        # Display plan
                        st.json(plan_data)
                        
                        # Stats
                        col_a, col_b = st.columns(2)
                        with col_a:
                            st.metric("Charts Generated", len(plan_data.get("charts", [])))
                        with col_b:
                            st.metric("Slides Generated", len(plan_data.get("slides", [])))
                    else:
                        st.error("JSON plan not found")
                
                with tab4:
                    st.markdown("### Generation Logs")
                    st.code(outputs.logs, language="text")
            
            else:
                status_container.markdown(
                    f'<div class="error-box"> <b>Error occurred</b><br>{outputs.logs}</div>',
                    unsafe_allow_html=True
                )
        
        except Exception as e:
            st.error(f"Error displaying results: {str(e)}")
            st.exception(e)
    


if __name__ == "__main__":
    main()

