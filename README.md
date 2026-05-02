![Service Request Tracker](index.jpg)

# 🏦 Bank Service Request Pending Task Tracker (Excel VBA Project)

A fully practical, real-world Excel VBA utility designed for bank officials handling **non-credit customer service requests** where some services are delivered instantly while others remain **pending for days**.

This tool prevents forgotten tasks, maintains proper records, and provides an organized system to **insert, update, close, search, and monitor** all pending customer service requests efficiently.

---

## 🎯 Problem This Project Solves

In day-to-day banking operations:

- Many customer requests cannot be completed immediately
- No structured record is kept for pending tasks
- Tasks are forgotten over time
- No tracking, reminders, or monitoring system exists
- Multiple requests for same account create confusion

This Excel VBA system acts like a **mini ticket management software** inside Excel.

---

## 🚀 Key Features

✅ Insert new service request (auto Ticket No)  
✅ Update existing request safely  
✅ Close completed tasks  
✅ Smart loading when multiple requests exist for same account  
✅ Search all requests by Account Number  
✅ Automatic Pending Today popup reminder on file open  
✅ Dashboard for monitoring workload  
✅ Monthly PDF report generation  
✅ Fully automated backend data handling  
✅ Designed exactly as real banking ticket tools work  

---

## 🗂️ Workbook Structure

| Sheet Name        | Purpose |
|-------------------|--------|
| `Entry_Form`      | User interface for adding/updating tasks |
| `Pending_Tasks`   | Backend database (do not edit manually) |
| `Search`          | View all requests of an account |
| `Dashboard`       | Live statistics and monitoring |

---

## 🧠 How It Works (Workflow)

### ➤ Adding a New Request
1. Fill form in `Entry_Form`
2. Click **Save Task**
3. Ticket number generated automatically

### ➤ Updating Existing Request
1. Enter Account No
2. Click **Load for Update**
3. If multiple records exist → selection popup appears
4. Choose correct ticket → data loads into form
5. Modify and click **Update Task**

### ➤ Closing a Task
- Load task → Click **Close Task**

### ➤ Searching Requests
- Go to `Search` sheet
- Enter Account Number
- View all related tickets

---

## ⏰ Automatic Reminder System

When the file opens:

> A popup shows count of all tasks whose **Due Date ≤ Today** and **Status ≠ Done**

This ensures no pending work is forgotten.

---

## 📄 Monthly Report

One click generates a **PDF report** of monthly completed tasks for record keeping and reporting to seniors.

---

## 🛠️ Technical Highlights

- Built using Excel + VBA (no external software)
- Uses Dictionary object for smart record selection
- Error-safe counting using `Application.CountIfs`
- Clean separation of frontend and backend
- Designed for “dirty data” reality of banking sheets

---

## 🔐 Important Instructions

- Do NOT edit `Pending_Tasks` sheet manually
- Always use buttons on `Entry_Form`
- Enable Macros when opening the file
- Keep Due Date column in proper Date format

---

## 💼 Real World Use Case

Suitable for handling:

- KYC updates
- ATM / Debit card issues
- Nominee addition
- Account corrections
- Passbook / statement requests
- Any service request that requires follow-up

---

## 🧩 Requirements

- Microsoft Excel with Macro support (.xlsm)
- Macros enabled

---

## 👨‍💻 Author

Designed specifically for bank officials to manage non-credit service workload efficiently using only Excel.

---

## 📌 Future Enhancements (Optional)

- User login tracking
- Email reminders
- Priority based color coding
- Data backup automation

---

### ⭐ If this project helped you, consider starring the repository!