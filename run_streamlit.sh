#!/bin/bash
# Launch Streamlit UI for GPT-5.2 Structured Artifacts Demo

echo "🚀 Starting GPT-5.2 Structured Artifacts Demo (Streamlit UI)..."
echo ""

# Check if .env file exists
if [ ! -f ".env" ]; then
    echo "⚠️  Warning: .env file not found"
    echo "   The app will show an error prompting you to add OPENROUTER_API_KEY"
    echo "   You can create .env from env.example: cp env.example .env"
    echo ""
fi

# Check if streamlit is installed
python -c "import streamlit" 2>/dev/null
if [ $? -ne 0 ]; then
    echo "📦 Installing Streamlit..."
    pip install -q streamlit
fi

echo "🌐 Launching Streamlit interface..."
echo "   URL: http://localhost:8501"
echo ""
echo "   Press Ctrl+C to stop the server"
echo ""

streamlit run app_streamlit.py

