using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerRowInsertionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a DataSet with related tables.
                // -----------------------------------------------------------------
                DataSet dataSet = new DataSet();

                // ----- Orders table -----
                DataTable orders = new DataTable("Orders");
                orders.Columns.Add("OrderID", typeof(int));
                orders.Columns.Add("OrderDate", typeof(DateTime));
                orders.Columns.Add("Customer", typeof(string));
                // This column will be used by the smart marker parameter RowInsert
                orders.Columns.Add("RowInsert", typeof(int));

                orders.Rows.Add(1001, new DateTime(2023, 1, 15), "Alpha Co.", 2);
                orders.Rows.Add(1002, new DateTime(2023, 2, 3), "Beta Ltd.", 0);
                orders.Rows.Add(1003, new DateTime(2023, 3, 21), "Gamma Inc.", 1);

                // ----- OrderDetails table (related to Orders) -----
                DataTable orderDetails = new DataTable("OrderDetails");
                orderDetails.Columns.Add("OrderID", typeof(int));
                orderDetails.Columns.Add("Product", typeof(string));
                orderDetails.Columns.Add("Quantity", typeof(int));

                orderDetails.Rows.Add(1001, "Laptop", 5);
                orderDetails.Rows.Add(1001, "Mouse", 10);
                orderDetails.Rows.Add(1002, "Keyboard", 7);
                orderDetails.Rows.Add(1003, "Monitor", 3);
                orderDetails.Rows.Add(1003, "Desk", 2);
                orderDetails.Rows.Add(1003, "Chair", 4);

                dataSet.Tables.Add(orders);
                dataSet.Tables.Add(orderDetails);

                // -----------------------------------------------------------------
                // 2. Build a template workbook programmatically.
                // -----------------------------------------------------------------
                Workbook templateWb = new Workbook();
                Worksheet ws = templateWb.Worksheets[0];
                Cells cells = ws.Cells;

                // Title
                cells["A1"].PutValue("Orders Report");
                ws.Cells.Merge(0, 0, 1, 5);

                // Apply style to the title cell (using GetStyle/SetStyle)
                Style titleStyle = cells["A1"].GetStyle();
                titleStyle.HorizontalAlignment = TextAlignmentType.Center;
                titleStyle.Font.IsBold = true;
                titleStyle.Font.Size = 14;
                cells["A1"].SetStyle(titleStyle);

                // Header for Orders
                int headerRow = 2;
                cells[headerRow, 0].PutValue("Order ID");
                cells[headerRow, 1].PutValue("Order Date");
                cells[headerRow, 2].PutValue("Customer");

                // Row insertion smart marker.
                // The value will be taken from the column "RowInsert" of the Orders table.
                // Placing the marker in a separate column (e.g., column D) prevents it from appearing in the final report.
                cells[headerRow + 1, 3].PutValue("&=Orders.RowInsert");

                // Data markers for Orders (they will be repeated for each row in the Orders table)
                cells[headerRow + 1, 0].PutValue("&=Orders.OrderID");
                cells[headerRow + 1, 1].PutValue("&=Orders.OrderDate");
                cells[headerRow + 1, 2].PutValue("&=Orders.Customer");

                // Header for OrderDetails (will be placed after each order)
                int detailsHeaderRow = headerRow + 3; // leave one row for possible inserted rows
                cells[detailsHeaderRow, 0].PutValue("Product");
                cells[detailsHeaderRow, 1].PutValue("Quantity");

                // Data markers for OrderDetails.
                // The smart marker parameter "RowInsert" can also be used here if needed.
                cells[detailsHeaderRow + 1, 0].PutValue("&=OrderDetails.Product");
                cells[detailsHeaderRow + 1, 1].PutValue("&=OrderDetails.Quantity");

                // -----------------------------------------------------------------
                // 3. Process the template with WorkbookDesigner.
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(templateWb);
                designer.SetDataSource(dataSet);
                designer.Process();

                // -----------------------------------------------------------------
                // 4. Save the result.
                // -----------------------------------------------------------------
                string outputPath = "OrdersReport.xlsx";
                templateWb.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Report generated successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the report:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}