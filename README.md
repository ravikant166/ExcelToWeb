# 📊 Excel-to-Web Table Explorer (Python Edition)

A lightweight, zero-npm Office Add-in that converts Excel tables into a modern, standalone HTML dashboard. This version uses a pure Python stack for hosting and certificate generation.

---

## 🚀 Key Features

* **No OpenSSL Required:** Certificates are generated using the Python `cryptography` library.
* **Single-File Updates:** Use the "Update dashboard.html" button in Excel to overwrite your existing dashboard instantly.
* **Modern Dashboard UI:** Includes Dark Mode, real-time filtering, automatic totals, and PDF/CSV export.
* **HTTPS Ready:** Built-in SSL handling to meet Excel's security requirements for local development.

---

## 🛠️ Installation & Setup

### 1. Prerequisites
* **Python 3.10+**
* **Pip** (Python package manager)

### 2. Install Python Dependencies
Open your terminal in the project folder and run:
```bash
pip install cryptography