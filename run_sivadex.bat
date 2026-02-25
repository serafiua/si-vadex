@echo off
rem Menyiapkan aplikasi Si-Vadex
pip install pandas openpyxl rapidfuzz --quiet

rem Menjalankan aplikasi
start /b pythonw main.py