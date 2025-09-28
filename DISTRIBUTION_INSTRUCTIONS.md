# MCQ Format Converter - Distribution Instructions

## For Clients

### What to provide to clients:
1. **`MCQ Format Converter.exe`** - The main executable file (located in `dist/` folder)
2. **Sample MCQ file** - `mcq_questions.txt` (optional, for testing)

### Client Requirements:
- **Windows 10/11** (64-bit)
- **No Python installation required** - Everything is bundled in the .exe file
- **No additional software needed**

### How clients use it:
1. Double-click `MCQ Format Converter.exe`
2. The application will open with a user-friendly GUI
3. Click "Browse..." to select their MCQ text file
4. Click "Save as..." to choose where to save the Excel file
5. Click "Convert to Excel" to start the conversion

### File Size:
- Executable size: ~30 MB (includes all required libraries)
- This is normal for Python applications converted to .exe

### Troubleshooting:
- If Windows shows a security warning, click "More info" → "Run anyway"
- The application may take a few seconds to start (this is normal)
- Make sure the MCQ text file follows the correct format (Q1., Q2., etc. with A., B., C., D. options)

### Support:
For any issues, contact: **Krutarth Raychura**

---

## For Developer (You)

### To create the executable:
```bash
python -m PyInstaller --onefile --windowed --icon=icon.png --name="MCQ Format Converter" mcq_converter.py
```

### Files generated:
- `dist/MCQ Format Converter.exe` - The final executable
- `build/` folder - Temporary build files (can be deleted)
- `MCQ Format Converter.spec` - PyInstaller specification file

### Distribution:
- Only share the `MCQ Format Converter.exe` file from the `dist/` folder
- Optionally include `mcq_questions.txt` as a sample file
- The executable is completely standalone and portable
