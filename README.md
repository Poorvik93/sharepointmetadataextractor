# SharePoint Metadata Pro 🚀

A high-performance, multi-user web application designed to extract full folder and file metadata from SharePoint Online without the slowness of traditional recursive crawling.

## ✨ Key Features

- **Extreme Speed**: Uses the SharePoint `RenderListDataAsStream` API to fetch 10,000+ items in a single request.
- **Silent Login**: Implements MSAL persistent caching. After your first login, the app remembers you—no more codes or login tabs!
- **Zero-Config UI**: Simply enter your SharePoint URL and Email. The app automatically discovers available Document Libraries if you're unsure of the name.
- **Smart Filtering**: Automatically strips out "noise" from your reports (skips `.git`, `node_modules`, `bin`, `obj`, `.vs`, and temporary files).
- **Professional Reports**: Generates a styled, sortable Excel report with file paths, sizes, depths, and timestamps.
- **MFA Compliant**: Uses Microsoft Device Code Flow, making it compatible with all corporate security policies and Multi-Factor Authentication.

## 🛠️ Technology Stack

- **Backend**: Python / Flask
- **Authentication**: MSAL (Microsoft Authentication Library) with Serializable Token Cache.
- **Data Access**: SharePoint REST API (`RenderListDataAsStream` endpoint).
- **Export Engine**: Pandas & OpenPyxl.
- **Frontend**: Vanilla JS with a premium Glassmorphism CSS design.

## 🚀 Getting Started

1. **Install Dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

2. **Run the Application**:
   ```bash
   python app.py
   ```

3. **Access the Tool**:
   Open your browser at `http://localhost:5000`.

## 📂 How It Works

1. **Input**: Enter the SharePoint Site URL and your Email.
2. **Auth**: The first time, you'll receive a code to enter at `microsoft.com/devicelogin`.
3. **Extraction**: The app hits the SharePoint "Streaming" endpoint. Instead of "walking" through folders one by one, it asks SharePoint for a flat list of every single item in the library at once.
4. **Filtering**: The app processes the stream in real-time, applying skip rules for system folders and hidden files.
5. **Download**: You receive a polished Excel file containing the full inventory of the site.

## 🛡️ Security & Privacy

- **No Passwords**: The app never sees or stores your password. All authentication happens on Microsoft's own secure pages.
- **Encrypted Cache**: Tokens are stored in `token_cache.bin`, which is managed by the Microsoft MSAL library.
- **Local Execution**: All data extraction happens locally on your machine or server; no data is sent to external third parties.

---
*Built for High-Performance Data Engineering at Star Knowledge.*
