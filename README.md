# Automating Desktop Excel Workbooks with xlwings

## Overview

A Python automation project using **xlwings** to connect two Excel workbooks and calculate the minimum property sale price required to break even after purchase costs, renovation expenses, selling costs and estimated capital gains tax.

The project addresses a practical question: How can you buy a home, enjoy making it your own through selected renovations, and avoid a nasty financial surprise when the time to consider selling it has arrived?

The goal is not to create a comprehensive property investment model or financial decision-support tool. The property scenario simply provides a practical backdrop for demonstrating Python automation.

The project demonstrates how Python can interact with desktop Excel workbooks, transfer data between them, trigger Excel calculations, retrieve results and save a separate output workbook.

**This approach can be used to automate a wide range of workflows in an office environment.**

## How It Works

The project consists of two Excel workbooks and a Python script.

### 1. Purchase Budget – Input Workbook

The user provides three inputs:

| Input | Description |
|---|---|
| `buyer_name` | Name of the buyer |
| `purchase_budget` | Available funds for the property down payment |
| `renovation_budget` | Available budget for renovations and improvements |

The purchase budget represents the buyer's own funds, corresponding to 10% of the assumed property purchase price.

Python reads these values from the input workbook using xlwings and validates the input before proceeding.

### 2. Property Calculator – Calculation Workbook

Python transfers the input values to the calculation workbook and adds the simulation date.

The workbook uses predefined assumptions and Excel formulas to calculate:

- Minimum break-even sale price
- Estimated outstanding mortgage
- Broker fee
- Hemnet Premium fee
- Deposit (10% of sale price)
- Final payment (90% of sale price)
- Mortgage repayment
- Net proceeds before and after estimated capital gains tax

The workbook also displays the buyer's name, original budget figures and simulation date.

### 3. Python Automation

The Python script manages the workflow:

1. Opens both Excel workbooks.
2. Reads and validates the user inputs.
3. Transfers the input values to the calculation workbook.
4. Triggers Excel recalculation.
5. Retrieves the calculated results.
6. Saves the calculation workbook as a new, timestamped output file.
7. Closes both workbooks.

If input validation fails, the script raises an appropriate exception and closes both workbooks.

The original calculation workbook is used as a template and is not overwritten.

## Model Assumptions

The calculation uses the following simplified assumptions:

| Parameter | Assumption |
|---|---:|
| Mortgage loan-to-value ratio | 90% |
| Broker fee | 3% of sale price |
| Hemnet Premium | €500 |
| Deposit | 10% |
| Final payment | 90% |
| Capital gains tax | 22% |
| Deductible renovation expenses | 50% of renovation budget |

The model assumes that the property is sold within five years and that renovation expenses qualify as deductible improvement repairs and maintenance, rather than basic improvements.

The 50% deductible renovation share is a simplified model assumption, not a general Swedish tax rule.

The mortgage calculation assumes no amortisation during the holding period. Actual mortgage balances will therefore differ.

## Break-Even Calculation

The break-even sale price is calculated by accounting for:

- Original purchase price
- Total renovation expenditure
- Broker fee
- Hemnet fee
- Estimated capital gains tax

The taxable capital gain is calculated using the purchase price, deductible renovation expenses and selling costs.

The model assumes that capital gains tax is 22% of a positive taxable gain.

## Technologies

- Python
- xlwings
- Microsoft Excel

## Skills Demonstrated

- Automating desktop Excel with Python
- Reading and writing Excel workbooks
- Transferring data between workbooks
- Triggering Excel calculations
- Retrieving calculated values from Excel
- Input validation and exception handling
- Working with file paths and timestamped output files
- Managing workbook lifecycles and resources

## Running the Project

### Requirements

- Windows
- An IDE (Visual Studio Code was used for this project)
- Python
- Microsoft Excel desktop application
- xlwings

Install xlwings:

```bash
pip install xlwings
```
For your convenience I have imported the Path library so it uses the Python's pathlib library to locate the project files. However, please make sure all project files are placed in the same directory before running the script.

Command to run the script:

```bash
python calculate_minimum_selling_price.py
```

The calculated results are displayed in the terminal, and a new timestamped Excel workbook is saved in the project directory.

## Project Scope

This project focuses on Python-driven Excel automation rather than financial modelling.

The two-workbook design demonstrates how Python can connect separate Excel-based tasks into a single automated workflow, while Excel handles the presentation and calculations.
