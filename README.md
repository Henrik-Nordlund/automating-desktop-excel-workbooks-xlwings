# Automating Desktop Excel Workbooks with xlwings

## Overview

A Python automation project using **xlwings** to connect two Excel workbooks and calculate the minimum property sale price required to break even after purchase costs, renovation expenses, selling costs and estimated capital gains tax.

The project addresses a practical question: How can you buy a home, enjoy making it your own through selected renovations, and avoid a nasty financial surprise when the time to consider selling it has arrived?

The goal is not to create a comprehensive property investment model or financial decision-support tool. The property scenario simply provides a practical backdrop for demonstrating Python automation.

The project demonstrates how Python can interact with desktop Excel workbooks to control them directly, transfer data between them and trigger Excel calculations. 

**This approach can be used to automate a wide range of workflows in an office environment.**

## How It Works

The project consists of two Excel workbooks:

### 1. Purchase Budget – Input Workbook

The user provides three inputs:

| Input | Description |
|---|---|
| `buyer_name` | Name of the buyer |
| `purchase_budget` | Available budget for the property purchase |
| `renovation_budget` | Available budget for renovations and improvements |

Python reads these values from the input workbook using xlwings.

### 2. Property Calculator – Calculation Workbook

Python transfers the input values to the calculation workbook.

The workbook uses predefined assumptions and Excel formulas to calculate:

- Break-even sale price
- Estimated outstanding mortgage
- Broker fee
- Hemnet Premium fee
- Deposit (10% of sale price)
- Final payment (90% of sale price)
- Mortgage repayment
- Net proceeds before and after estimated capital gains tax

The workbook also displays the buyer's name and the original budget figures.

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
- Working with Excel formulas and calculations
- Handling input values and calculation dependencies
- Structuring a practical Python automation workflow

## Project Scope

This project focuses on Python-driven Excel automation rather than financial modelling.

The two-workbook design demonstrates how Python can connect separate Excel-based tasks into a single automated workflow, while Excel handles the presentation and calculations.
