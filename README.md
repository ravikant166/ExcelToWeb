# 📊 Excel-to-Web Table Explorer

A lightweight, **npm-free** Office Add-in for Excel that scans your workbook for tables and generates a standalone, modern HTML dashboard. Features include dark mode, dynamic filtering, real-time totals, and PDF/CSV export capabilities.

---

## 🚀 Key Features

* **Zero Dependencies:** No `node_modules`. Runs on a native Python SSL server.
* **Instant Web Export:** Converts selected Excel tables into a portable `.html` site.
* **Dynamic UI:** Includes a global Dark Mode toggle and tabbed navigation for multiple sheets.
* **Data Tools:** Real-time column filtering, automatic sum/total calculations in the footer, and high-quality PDF/CSV exports.

---

## 🛠️ Installation & Setup

### 1. Prerequisites
* **Python 3.10+** (Required to run the local server).
* **OpenSSL** (Usually included with Git Bash or macOS/Linux) to generate secure local certificates.

### 2. Getting Started
1.  **Clone the Repository:**
    ```bash
    git clone [https://github.com/YOUR_USERNAME/YOUR_REPO_NAME.git](https://github.com/YOUR_USERNAME/YOUR_REPO_NAME.git)
    cd YOUR_REPO_NAME
    ```

2.  **Launch the Server:**
    Double-click the `run_server.bat` file (Windows) or run:
    ```bash
    python server.py
    ```
    *Note: The first time you run this, it will automatically generate `cert.pem` and `key.pem` files.*

3.  **Trust the Local Certificate:**
    Because the add-in uses HTTPS, you must visit [https://localhost:3000](https://localhost:3000) in your browser and click **"Advanced" -> "Proceed to localhost (unsafe)"**. This allows Excel to load the local files.

---

## 📎 How to Sideload in Excel

1.  Open **Excel** (Desktop or Web).
2.  Go to the **Insert** tab.
3.  Select **My Add-ins** > **Upload My Add-in**.
4.  Browse and select the `manifest.xml` file located in this project folder.

---

## 📁 Project Structure

* `taskpane.html` - The UI for the Excel taskpane.
* `taskpane.js` - Logic for table scanning and web-site generation.
* `taskpane.css` - Custom styling for the add-in.
* `server.py` - Lightweight Python HTTPS server.
* `run_server.bat` - One-click launcher for Windows users.
* `manifest.xml` - The bridge between Excel and this code.

---

## 🛡️ License
Distributed under the MIT License. See `LICENSE` for more information.