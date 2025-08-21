@echo off
setlocal ENABLEDELAYEDEXPANSION
echo [RUN] Invoice PDF Builder
python "%~dp0invoice_builder_pdf.py"
pause
