
# CRM AMK - Customer Relationship Management System

**A desktop CRM solution for AMK, a decorative stone veneer panel supplier in Kyrgyzstan**

---

##  Overview

CRM AMK is a desktop application developed to replace manual paper-based customer management at AMK. The company previously managed all customer records, orders, and brigade assignments on paper, leading to frequent data loss, missed follow-ups, and no visibility into sales performance.

This system provides a reliable, free, and offline-capable CRM tailored for Kyrgyz SMEs.

---

##  Problem Solved

- **Data Loss** – Paper records frequently misplaced or destroyed
- **No Sales Tracking** – No accountability for which manager acquired which customer
- **Missed Follow-ups** – Inconsistent customer communication
- **Brigade Confusion** – No reliable record of installation team assignments
- **Market Gap** – Foreign CRMs are expensive ($15–50/user/month) and require internet; local CRMs have poor reputation

---

##  Key Features

| Feature | Description |
|---------|-------------|
| **Authentication** | Secure login with SHA-256 password hashing |
| **Dashboard** | Live metrics: total orders, active orders, brigades count |
| **Client Management** | Add, edit, delete, view customer records |
| **Order Workflow** | New → In Progress → Completed (auto-archived) |
| **Brigade Management** | Create/delete teams; deletion blocked if assigned to orders |
| **Order History** | Read-only view of completed orders |
| **Excel Export** | Export any table to `.xlsx` |
| **Cloud Backup** | Automatic Firebase sync in background thread |
| **Offline Support** | Works without internet; syncs when connection returns |

---

## 🛠️ Technologies

| Component | Technology |
|-----------|------------|
| **Language** | Python 3.14 |
| **GUI** | PyQt6 |
| **Local DB** | SQLite |
| **Cloud Sync** | Firebase Realtime Database |
| **Excel Export** | OpenPyXL |
| **Packaging** | PyInstaller (single `.exe`) |

---

##  Database Structure

The system uses four tables:

- `clients` – Customer details (name, phone, address, notes)
- `brigades` – Installation teams (name, foreman, phone)
- `orders` – Links clients and brigades; tracks status and dates
- `users` – Admin credentials (hashed passwords)

**Relationships:**
- One client → Many orders
- One brigade → Many orders

---

##  Installation

### Prerequisites
- Python 3.14+
- Firebase account (for cloud sync)

### Steps

```bash
# Clone repository
git clone https://github.com/engene18/CRM_AMK.git
cd CRM_AMK

# Install dependencies
pip install -r requirements.txt

# Run application
python main_pyqt.py
```

### Default Login
- **Username:** `admin`
- **Password:** `admin`

---

##  Packaging

Create a standalone `.exe` file:

```bash
pyinstaller --onefile --windowed --add-data "style.qss;." main_pyqt.py
```

---

##  Testing

All 12 functional test cases passed, covering:
- Authentication
- CRUD operations (clients, orders, brigades)
- Order workflow (New → In Progress → Completed)
- Search/filter functionality
- Excel export
- Deletion constraints
- Firebase sync

---

##  Limitations

| Limitation | Description |
|------------|-------------|
| **Single User** | Currently supports one admin account; no role-based access |
| **No Sync Retry** | Failed Firebase uploads don't retry automatically |
| **No Print** | Must export to Excel and print externally |
| **Embedded Credentials** | Firebase keys stored in plain text (low risk for internal use) |

---

##  Future Work

- Kyrgyz language support
- Advanced reporting with charts
- SMS/email notifications
- Mobile application
- Audit log for record changes

---

##  Team

| Name | 
|------|
| Rim Younes Elsayed | 
| Maryam Kasymova |

**Instructor:** Mr. Mirlan Nurbekov  
**Group:** SCA-23B  
**Date:** Spring Semester 2026  

---

**Demo Video:** [t.me/+kBsMpsv2HLkwNGZi](https://t.me/+kBsMpsv2HLkwNGZi)

---

*Built with Python, Qt6, SQLite, and Firebase.*
