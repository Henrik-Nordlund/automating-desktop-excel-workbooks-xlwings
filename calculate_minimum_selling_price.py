import xlwings as xw
from datetime import date, datetime
from pathlib import Path

project_folder = Path(__file__).parent

wb_input = xw.Book(project_folder / "Inputs to Selling Price Calculation.xlsx")

wb_calculation = xw.Book(project_folder / "Selling Price Calculation – Calculation Workbook.xlsx")

ws_input = wb_input.sheets[0]

ws_calculation = wb_calculation.sheets[0]


try:
    # Check that user entered a name
    user_name = ws_input.range("C4").value

    if not user_name:
        raise ValueError("Please enter a name in cell C4.")

    # Check that budget inputs are numbers
    purchase_budget = ws_input.range("C6").value
    renovation_budget = ws_input.range("C8").value

    if not isinstance(purchase_budget, (int, float)):
        raise TypeError("Purchase budget must be a number.")

    if not isinstance(renovation_budget, (int, float)):
        raise TypeError("Renovation budget must be a number.")

    # Add the date of simulation
    ws_calculation.range("C13").value = date.today()

    # Transfer user inputs
    ws_calculation.range("C5").value = user_name
    ws_calculation.range("C7").value = purchase_budget
    ws_calculation.range("C9").value = renovation_budget

    # Trigger Excel recalculation
    wb_calculation.app.calculate()

    # Read calculation results
    broker_fee = ws_calculation.range("K5").value
    cash_after_deposit = ws_calculation.range("K7").value
    cash_after_final_payment = ws_calculation.range("K9").value
    capital_gain = ws_calculation.range("K11").value
    tax = ws_calculation.range("K13").value
    minimum_selling_price = ws_calculation.range("K15").value

    # Save calculation results as a new workbook
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

    output_file = (
    project_folder
    / f"Selling Price Calculation – Results_{timestamp}.xlsx"
)

   
    wb_calculation.save(output_file)

    # Display calculation results
    print("\nCalculation Results")
    print("-------------------")
    print("Broker's Fee:", broker_fee)
    print("Cash received after deposit:", cash_after_deposit)
    print("Cash received after final payment:", cash_after_final_payment)
    print("Capital Gain:", capital_gain)
    print("Tax:", tax)
    print("Minimum Selling Price:", minimum_selling_price)

finally:
    wb_input.close()
    wb_calculation.close()
