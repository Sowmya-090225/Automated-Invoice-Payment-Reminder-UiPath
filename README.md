# Automated Invoice Payment Reminder (UiPath RPA)

![UiPath](https://img.shields.io/badge/UiPath-Studio%202024.10-orange?logo=uipath)
![RPA](https://img.shields.io/badge/RPA-Finance%20Automation-blue)
![Platform](https://img.shields.io/badge/Target-Windows%20.NET%206%2F8-lightgrey)
![License](https://img.shields.io/badge/License-MIT-green)

An end-to-end Robotic Process Automation (RPA) project built using **UiPath Studio 2024.10**. The robot automates the repetitive Accounts Receivable (AR) task of tracking overdue customer invoices, drafting personalized payment reminder notices, and updating audit statuses in Excel.

---

## 🌟 Key Highlights

- **Zero-Dependency Workbook Activities:** Uses background OpenXML activities (`Read Range Workbook` / `Write Range Workbook`) without requiring Microsoft Office Excel installed on the machine.
- **In-Memory DataTable Processing:** Ingests and processes tabular data in RAM, finishing batch evaluations in under **2 seconds**.
- **Dynamic Email Drafting:** Evaluates payment statuses and due dates against system time, generating tailored reminder drafts with customer name, invoice ID, amount, and due date.
- **Non-Destructive Reporting:** Preserves raw input data intact by generating a separate updated audit report (`Output/ProcessedInvoices.xlsx`).
- **Enterprise-Ready Design:** Structured logging, fault-tolerant `Try Catch` exception containment, and clean modular sequences.

---

## 🏗️ Architecture & Workflow

```text
[Input/Invoices.xlsx]
       │
       ▼ (Read Range Workbook)
[DataTable (dtInvoices) in Memory]
       │
       ▼ (For Each Row Iteration)
[Decision Logic: Status == UNPAID & DueDate < Today]
       ├── YES (Overdue) ──► Generate Email Draft -> Save to Emails/Reminder_INV.txt
       │                 ──► Update Reminder Status = 'Draft Created'
       │                 ──► Increment Overdue Counter
       └── NO (Paid/Due) ──► Skip & Log Trace
       │
       ▼ (Write Range Workbook)
[Output/ProcessedInvoices.xlsx] + Execution Audit Logs
```

---

## 📁 Repository Structure

```text
AutomatedInvoicePaymentReminder/
├── Main.xaml                      # Main UiPath workflow file
├── project.json                   # UiPath project configuration & dependencies
├── Input/
│   └── Invoices.xlsx              # Sample input records (10 realistic invoices)
├── Output/
│   └── ProcessedInvoices.xlsx     # Processed output report with updated reminder status
├── Emails/                        # Generated personalized customer reminder drafts
│   ├── Reminder_INV-1001.txt
│   ├── Reminder_INV-1002.txt
│   ├── Reminder_INV-1005.txt
│   ├── Reminder_INV-1006.txt
│   └── Reminder_INV-1009.txt
└── Documentation/
    ├── ProjectDocumentation.docx  # Full project report and business case
    ├── CodeExplanation.docx       # Line-by-line guide of all expressions
    ├── WorkflowExplanation.docx   # Activity-by-activity breakdown
    └── InterviewGuide.docx        # 15 review Q&As and elevator pitch scripts
```

---

## 📊 Sample Input vs. Output

### Input (`Input/Invoices.xlsx`)
| Invoice ID | Customer Name | Amount | Due Date | Payment Status | Reminder Status |
|:---|:---|:---|:---|:---|:---|
| INV-1001 | Acme Corp | \$1,500.00 | 2026-11-15 | Unpaid | *(empty)* |
| INV-1003 | Apex Logistics | \$850.00 | 2026-10-31 | Paid | *(empty)* |
| INV-1004 | BlueSky Retailers | \$4,120.00 | 2026-12-05 | Unpaid | *(empty)* |

### Output (`Output/ProcessedInvoices.xlsx`)
| Invoice ID | Customer Name | Amount | Due Date | Payment Status | Reminder Status |
|:---|:---|:---|:---|:---|:---|
| INV-1001 | Acme Corp | \$1,500.00 | 2026-11-15 | Unpaid | **Draft Created** |
| INV-1003 | Apex Logistics | \$850.00 | 2026-10-31 | Paid | *(empty)* |
| INV-1004 | BlueSky Retailers | \$4,120.00 | 2026-12-05 | Unpaid | *(empty)* |

---

## 🚀 How to Run

1. Clone or download this repository:
   ```bash
   git clone https://github.com/<your-username>/<repo-name>.git
   ```
2. Open **UiPath Studio** (Version 2024.10 or compatible).
3. Click **Open a Local Project** and select `project.json`.
4. Press **`F5`** (or click **Run File**).
5. Check the `Emails/` folder for generated drafts and `Output/ProcessedInvoices.xlsx` for results!

---

## 🛠️ Built With

- **UiPath Studio 2024.10**
- **UiPath.Excel.Activities (2.24.4)**
- **UiPath.System.Activities (24.10.7)**
- **UiPath.Mail.Activities (1.24.11)**
- **Visual Basic .NET**
