
# Petit Sou — Personal Finance Management with Excel VBA

**A personalized personal finance and budget management application built with Microsoft Excel and VBA, combining transaction management, adaptive budget planning, automated alerts, and monthly financial reporting.**

## 1. Project Overview

Petit Sou is a macro-enabled Excel application designed to help users manage their personal finances through structured data management and automated financial workflows.

The application combines interactive VBA forms, personalized financial profiling, dynamic budget monitoring, and visual reporting in one integrated workbook.

Its main objective is to make everyday financial management more structured and accessible while reducing repetitive manual operations.

## 2. Application Preview

### 2.1 Main Dashboard

The central interface provides an overview of personal finances, including account information, monthly budgets, expense distribution, and financial analysis.

![Petit Sou Main Dashboard](captures/Main-Dashboard.png)

### 2.2 Personalized Financial Profile

An interactive questionnaire collects information about users' financial habits and available cash to generate personalized financial parameters and budget thresholds.

<p align="center">
  <img src="captures/Financial-Profile-Quiz.webp" width="380" alt="Financial Profile Questionnaire">
</p>

### 2.3 Transaction Management

An interactive VBA UserForm allows users to record income and expenses by specifying the date, amount, transaction type, account, category, and comments.

<p align="center">
  <img src="captures/Transaction-Management.webp" width="380" alt="Transaction Entry Form">
</p>

### 2.4 Budget Management

Users can configure monthly budgets by category and review the allocation of their financial resources through detailed tables and automatically generated charts.

<p align="center">
  <img src="captures/Budget-Management.png" width="520" alt="Monthly Budget Management">
</p>

### 2.5 Monthly Financial Reporting

The monthly analysis interface provides:
- Remaining budget summaries.
- Number of categories exceeding or approaching budget thresholds.
- Personalized financial recommendations.
- Expense distribution charts.
- Remaining budget visualization by category.

<p align="center">
  <img src="captures/Monthly-Financial-Report.png" width="520" alt="Monthly Financial Report">
</p>

## 3. Core Features

### 3.1 Personalized Financial Profiling

- Interactive financial questionnaire.
- Profile scoring based on user responses.
- Personalized budget warning and alert thresholds.
- Recommended budget calculation based on available cash.

### 3.2 Income & Expense Management

- Interactive transaction entry forms.
- Income and expense classification.
- Multiple account selection.
- Date and amount validation.
- Automatic recording in dedicated financial data worksheets.

### 3.3 Dynamic Budget Management

- Monthly budget configuration by category.
- Automatic calculation of total monthly budgets.
- Comparison between planned budgets and available cash.
- Budget validation against personalized financial thresholds.

### 3.4 Automated Budget Alerts

- Monitoring of cumulative monthly expenses by category.
- Comparison between actual spending and allocated budgets.
- Personalized warning and alert thresholds.
- Notifications when spending approaches or exceeds budget limits.

### 3.5 Monthly Financial Reporting

- Month-based expense and budget selection.
- Automatic extraction of relevant financial records.
- Expense aggregation by category.
- Budget distribution analysis.
- Dynamically generated pie charts.

### 3.6 Automated Dashboard & Reminders

- Date-based dashboard updates.
- Monthly progress visualization.
- Financial management reminders.
- Centralized access to transaction, budget, and reporting functions.

## 4. Application Architecture

The application is organized into three main VBA modules and five interactive UserForms.

| Component | Responsibility |
|---|---|
| `Comptes_main` | Application initialization, dashboard reminders, user profile management and form navigation. |
| `DetailBudget` | Monthly budget extraction, category aggregation and budget visualization. |
| `DetailExpense` | Monthly expense extraction, category aggregation and expense visualization. |
| `UserForm_quiz` | Financial questionnaire and personalized profile generation. |
| `UserForm_transaction` | Transaction validation, recording and budget monitoring. |
| `UserForm_budget` | Monthly budget configuration and financial threshold checks. |
| `UserForm_DetailBudget` | Monthly budget reporting interface. |
| `UserForm_DetailExpense` | Monthly expense reporting interface. |

## 5. Workbook Data Structure

| Worksheet | Role |
|---|---|
| `COMPTES` | Main application interface and dashboard. |
| `Data_Expenses` | Expense transaction records. |
| `Data_Revenu` | Income transaction records. |
| `Settings_Budget` | Monthly budget configuration. |
| `User_Profile` | Personalized financial parameters. |
| `cat_old` | Legacy category reference data. |

## 6. Technology Stack

- **Microsoft Excel** — Application interface and financial data management.
- **VBA (Visual Basic for Applications)** — Workflow automation and application logic.
- **Excel Worksheets** — Structured financial data storage.
- **Excel UserForms** — Interactive user interfaces and data input.
- **Excel Chart Objects** — Financial visualization and reporting.
- **Scripting.Dictionary** — Category-based data aggregation.

## 7. Getting Started

### Requirements

- Microsoft Excel Desktop.
- Macro-enabled workbook support (`.xlsm`).

### Installation & Usage

1. Clone or download this repository.
2. Open `Petit_Sou_v4.5.xlsm` using Microsoft Excel Desktop.
3. Enable macros if prompted and if you trust the workbook.
4. Access the main `COMPTES` interface.
5. Complete the financial questionnaire to generate a personalized profile.
6. Record income and expenses.
7. Configure monthly budgets by category.
8. Explore monthly financial reports and dashboard visualizations.

**Note:** This application relies on VBA macros. Some automated functions may not work in Excel Online or spreadsheet applications without VBA support.

## 8. Repository Structure

```text
excel-vba-automation/
│
├── captures/
│   ├── Main-Dashboard.png
│   ├── Financial-Profile-Quiz.webp
│   ├── Transaction-Management.webp
│   ├── Budget-Management.png
│   └── Monthly-Financial-Report.png
│
├── VBA_Source/
│   ├── Comptes_main.bas
│   ├── DetailBudget.bas
│   ├── DetailExpense.bas
│   ├── UserForm_quiz.frm
│   ├── UserForm_quiz.frx
│   ├── UserForm_transaction.frm
│   ├── UserForm_transaction.frx
│   ├── UserForm_budget.frm
│   ├── UserForm_budget.frx
│   ├── UserForm_DetailBudget.frm
│   ├── UserForm_DetailBudget.frx
│   ├── UserForm_DetailExpense.frm
│   └── UserForm_DetailExpense.frx
│
├── Petit_Sou_v4.5.xlsm
├── README.md
└── index.html
```

## 9. Project Objectives

Petit Sou demonstrates the application of VBA programming to a practical financial management scenario, focusing on:

- Interactive spreadsheet application development.
- Business logic implementation.
- Input validation and data management.
- Personalized threshold-based monitoring.
- Automated reporting and visualization.
- Integration of user interaction with financial data processing.

## 10. Future Improvements

Potential development directions include:

- Enhanced financial data visualization.
- More advanced budget forecasting.
- Improved financial risk analysis.
- Additional automated reporting functions.
- Further optimization of VBA modules and data management.


[GitHub Profile](https://github.com/adawangfr-pixel)
