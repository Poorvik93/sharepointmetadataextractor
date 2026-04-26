"""
SharePoint Connection Configuration
====================================
Authentication: Browser-based login (Device Code Flow)
  - No Azure App registration needed
  - Works with MFA
  - Just run the script and follow the on-screen link
"""

# App handles URLs dynamically, no target hardcoding needed here.

# The document library to start from.
# Open SharePoint in browser → left sidebar shows the library name
# Common values: "Shared Documents", "Documents", "General"
ROOT_FOLDER = "Shared Documents"

# ─── Output Settings ─────────────────────────────────────────────────────────
OUTPUT_FILE = "sharepoint_metadata.xlsx"

# File types to include (set to None to include ALL file types)
# Example: [".xlsx", ".docx", ".pdf", ".txt"]
FILTER_EXTENSIONS = None

# Set to True to skip internal SharePoint folders like "Forms"
SKIP_HIDDEN_FOLDERS = True

# SharePoint internal folders to always skip
HIDDEN_FOLDER_NAMES = {"Forms", "_catalogs", "_private", "Style Library"}

# Skip folders starting with a dot (.git, .vs, .idea, .vscode, etc.)
SKIP_DOT_FOLDERS = True

# Skip known package / library / build output folders (they contain thousands of files)
# These are NuGet packages, npm, Python venvs, VS build output, etc.
SKIP_PACKAGE_FOLDERS = True
PACKAGE_FOLDER_NAMES = {
    # NuGet / .NET
    "packages", "bin", "obj", ".vs",
    # Node.js
    "node_modules",
    # Python
    "__pycache__", ".venv", "venv", "env", "site-packages",
    # General VCS / IDE
    ".git", ".svn", ".hg", ".idea", ".vscode",
    # Build / dist
    "dist", "build", "out", "target", "release", "debug",
    # Vendor
    "vendor", "lib", "libs", ".folders", "bin", "obj"
}

# Skip files starting with a dot (.gitignore, .signature.p7s, .env, etc.)
SKIP_DOT_FILES = True

# ─── Auth (Do Not Change) ─────────────────────────────────────────────────────
import os
import tempfile

_MSAL_CLIENT_ID = "9bc3ab49-b65d-410a-85ad-de819febfddc"
_MSAL_AUTHORITY = "https://login.microsoftonline.com/organizations"
_MSAL_SCOPES    = [] # Dynamically set in app.py
_TOKEN_CACHE    = os.path.join(tempfile.gettempdir(), "token_cache.bin")   # cached so you only log in once
