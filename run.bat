@echo off
chcp 65001 > nul
python pdf_preview_extractor.py
if errorlevel 1 pause
