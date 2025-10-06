#!/bin/bash
# Start the BAI-JE Transaction Matcher Web Application

echo "🚀 Starting BAI-JE Transaction Matcher..."
echo ""
echo "The application will be available at:"
echo "👉 http://localhost:5000"
echo ""
echo "Press Ctrl+C to stop the server"
echo ""

cd "$(dirname "$0")"
python3 app.py
