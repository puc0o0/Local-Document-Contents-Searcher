# Local-Document-Contents-Searcher

DocumentSearch is a local document search app for Windows 11 x64 with an English interface. It indexes PDF, Markdown, TXT, HWP 5.0, HWPX, DOCX, XLSX, XLS, and PPTX files. It supports English and Korean text, exact and similar matches, file type filters, incremental indexing, and PDF-to-Markdown conversion.
#You can also make an executable file using pyinstaller and use it.

## First-time setup
1. Install the standard **Python 3.14 x64** runtime with Tcl/Tk from the [official Python downloads for Windows](https://www.python.org/downloads/windows/). An existing standard Python 3.12 x64 installation with Tcl/Tk also works. If your installer offers **Add Python to PATH**, enable it.

   If you installed Python Install Manager, open a new PowerShell window and run `pymanager install 3.14` to install the runtime. See the [Python Windows installation guide](https://docs.python.org/3.14/using/windows.html).
2. On GitHub, choose **Code → Download ZIP**, then extract the ZIP and open the extracted project folder. If you cloned the repository, open your local copy.
3. Double-click **`Setup_DocumentSearch.bat`**. It finds Python, creates a `.venv` folder, and installs the packages in `requirements.txt`. Internet access to PyPI or your configured package mirror is usually needed for this step. Wait for **Setup complete**.
4. Double-click **`DocumentSearch.bat`** to open the app. Use this file for daily launches. Run setup again if the app's requirements change or if you move the source folder.

## Search documents
Choose a folder to index. Use the format filter to limit results to a file type. **Exact** matches the entire value of an Excel cell or a standalone phrase in other documents. **Similar** includes exact matches, spacing variants, partial matches, and single-character typos. Typo matching applies to terms of 4–80 characters, excluding spaces.

Search and indexing run offline after setup. The app reads the original documents and stores its settings and indexes in `%LOCALAPPDATA%\DocumentSearch`. PDF-to-Markdown creates a separate file. File names, sheet names, and document text retain their original language.

## Troubleshooting
- **Python was not found.** Verify that the Python runtime is installed, then open a new PowerShell window in the project folder. If Python works through its launcher, run `py -3.14 -m venv .venv`, then run `Setup_DocumentSearch.bat` again. Use `-3.12` if you installed Python 3.12.
- **Setup failed to install packages.** Check network access to PyPI or your organization's package mirror. To capture the exact error, run `.\Setup_DocumentSearch.bat` from PowerShell in the project folder.
- **Setup cannot use `.venv`.** Rename `.venv` and run setup again to recreate it. Settings and indexes are stored separately.
- **Setup was interrupted and reports a lock.** Close all setup windows, then remove the empty `.documentsearch-setup-lock` folder if it remains and restart setup.

See [Third-party software](THIRD_PARTY.txt) for dependency information.
