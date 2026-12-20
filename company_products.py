from openpyxl import load_workbook

def question_2():

    wb = load_workbook("company_records.xlsx")
    ws = wb["Products"]

    headings = [cell.value for cell in ws[1]]

    if "Inventory_Value" not in headings:
        ws.cell(row=1, column=ws.max_column + 1,
                value="Inventory_Value")

    if "Stock_Status" not in headings:
        ws.cell(row=1, column=ws.max_column + 1,
                value="Stock_Status")

    headings = [cell.value for cell in ws[1]]

    inventory_col = headings.index("Inventory_Value") + 1
    status_col = headings.index("Stock_Status") + 1

    total_inventory = 0
    low_stock_products = []

    print("Products with stock below 10")

    for row_num in range(2, ws.max_row + 1):

        product_id = ws.cell(row_num, 1).value
        name = ws.cell(row_num, 2).value
        category = ws.cell(row_num, 3).value
        price = ws.cell(row_num, 4).value
        stock = ws.cell(row_num, 5).value

        inventory_value = price * stock
        total_inventory += inventory_value

        if stock == 0:
            stock_status = "Out of Stock"

        elif stock < 5:
            stock_status = "Critical"

        elif stock <= 10:
            stock_status = "Low Stock"

        else:
            stock_status = "Available"

        ws.cell(row_num, inventory_col, inventory_value)
        ws.cell(row_num, status_col, stock_status)

        if stock < 10:

            product = [
                product_id, name, category,
                price, stock, inventory_value, stock_status
            ]

            low_stock_products.append(product)
            print(product)

    print("\nInventory Value of All Products")

    for row_num in range(2, ws.max_row + 1):
        print(
            ws.cell(row_num, 2).value,
            "=",
            ws.cell(row_num, inventory_col).value
        )

    print("Total Inventory Value:", total_inventory)

    if "Low_Stock_Report" in wb.sheetnames:
        del wb["Low_Stock_Report"]

    report = wb.create_sheet("Low_Stock_Report")

    report.append([
        "Product_ID", "Product_Name", "Category",
        "Price", "Stock", "Inventory_Value", "Stock_Status"
    ])

    for product in low_stock_products:
        report.append(product)

    wb.save("company_records.xlsx")

    print("Low_Stock_Report created successfully")

    wb.close()

