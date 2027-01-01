// Title: Bind a multi‑table DataSet to separate smart‑marker groups using WorkbookDesigner.SetDataSource in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# bind DataSet with Orders and Details tables to smart marker groups | SetDataSource multiple tables smart markers Aspose.Cells example | Using WorkbookDesigner to populate Excel from a DataSet containing several DataTables | Map DataSet tables to smart marker groups by name in Aspose.Cells | Generate Excel report with orders and line items using smart markers in C# | Aspose.Cells smart marker group for each DataTable in a DataSet
// Tags: WorkbookDesigner SetDataSource multi-table DataSet | smart marker group mapping by DataTable name | populate Excel with Orders and Details using smart markers | C# Aspose.Cells generate report from DataSet | Excel Xlsx output with smart markers

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerDataSetExample
{
    // The example creates a DataSet with 'Orders' and 'Details' tables, defines corresponding smart‑marker groups in an Excel template, binds the entire DataSet to a WorkbookDesigner via SetDataSource (tables are matched to groups by name), processes the smart markers, and saves the populated workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------
            // 1. Prepare the DataSet with two tables: Orders and Details
            // -----------------------------
            DataSet dataSet = new DataSet();

            // ----- Orders table -----
            DataTable ordersTable = new DataTable("Orders");
            ordersTable.Columns.Add("OrderID", typeof(int));
            ordersTable.Columns.Add("OrderDate", typeof(DateTime));

            ordersTable.Rows.Add(1001, new DateTime(2023, 1, 15));
            ordersTable.Rows.Add(1002, new DateTime(2023, 2, 20));
            ordersTable.Rows.Add(1003, new DateTime(2023, 3, 5));

            dataSet.Tables.Add(ordersTable);

            // ----- Details table -----
            DataTable detailsTable = new DataTable("Details");
            detailsTable.Columns.Add("OrderID", typeof(int));
            detailsTable.Columns.Add("ProductName", typeof(string));
            detailsTable.Columns.Add("Quantity", typeof(int));
            detailsTable.Columns.Add("UnitPrice", typeof(decimal));

            detailsTable.Rows.Add(1001, "Chai", 10, 18.00m);
            detailsTable.Rows.Add(1001, "Chang", 5, 19.00m);
            detailsTable.Rows.Add(1002, "Aniseed Syrup", 7, 10.00m);
            detailsTable.Rows.Add(1003, "Chef Anton's Cajun Seasoning", 3, 22.00m);
            detailsTable.Rows.Add(1003, "Chef Anton's Gumbo Mix", 2, 21.35m);

            dataSet.Tables.Add(detailsTable);

            // -----------------------------
            // 2. Build a workbook template with smart markers
            // -----------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header for Orders section
            cells["A1"].PutValue("Orders");
            // Smart marker group start for Orders
            cells["A2"].PutValue("&=Orders");
            // Column headers inside the group
            cells["A3"].PutValue("Order ID");
            cells["B3"].PutValue("Order Date");
            // Smart markers that will be repeated for each order row
            cells["A4"].PutValue("&=Orders.OrderID");
            cells["B4"].PutValue("&=Orders.OrderDate");

            // Leave a blank row between sections
            int detailsStartRow = 7;

            // Header for Details section
            cells[$"A{detailsStartRow - 1}"].PutValue("Details");
            // Smart marker group start for Details
            cells[$"A{detailsStartRow}"].PutValue("&=Details");
            // Column headers inside the group
            cells[$"A{detailsStartRow + 1}"].PutValue("Product");
            cells[$"B{detailsStartRow + 1}"].PutValue("Qty");
            cells[$"C{detailsStartRow + 1}"].PutValue("Unit Price");
            // Smart markers that will be repeated for each detail row
            cells[$"A{detailsStartRow + 2}"].PutValue("&=Details.ProductName");
            cells[$"B{detailsStartRow + 2}"].PutValue("&=Details.Quantity");
            cells[$"C{detailsStartRow + 2}"].PutValue("&=Details.UnitPrice");

            // -----------------------------
            // 3. Bind the DataSet to the WorkbookDesigner
            // -----------------------------
            WorkbookDesigner designer = new WorkbookDesigner
            {
                Workbook = workbook
            };

            // Set the whole DataSet; tables are matched by name to smart marker groups
            designer.SetDataSource(dataSet);

            // Process smart markers
            designer.Process();

            // -----------------------------
            // 4. Save the result and display a simple confirmation
            // -----------------------------
            string outputPath = "SmartMarkerDataSetOutput.xlsx";
            designer.Workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook generated successfully: {outputPath}");
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}
