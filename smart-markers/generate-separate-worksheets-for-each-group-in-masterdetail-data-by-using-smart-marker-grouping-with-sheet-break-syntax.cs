// Title: Create a separate worksheet for each order using Aspose.Cells smart markers with ?Sheet grouping in C#
// Common Searches: C# Aspose.Cells smart marker ?Sheet to generate one worksheet per master record | How to split a master‑detail DataSet into multiple sheets using WorkbookDesigner | Aspose.Cells example for creating separate Excel tabs for each group in a DataSet | Using smart markers start/end with sheet break to produce worksheets per order in C# | Aspose.Cells generate multiple worksheets from relational tables with smart markers
// Tags: smart marker sheet break syntax | WorkbookDesigner multiple worksheet generation | C# master‑detail dataset grouping | Aspose.Cells create worksheets per group | smart markers start end grouping

using System;
using System.Data;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace SmartMarkerGroupingDemo
{
    // The sample builds a DataSet containing Orders (master) and Details (detail) tables linked by OrderID, designs a template workbook with smart markers—including the "?Sheet" suffix to start a new worksheet for each Order group—processes the template using WorkbookDesigner, and saves the result as GroupedOrders.xlsx, listing the generated worksheet names.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare master‑detail data in a DataSet
                // ------------------------------------------------------------
                DataSet dataSet = new DataSet();

                // Master table: Orders
                DataTable orders = new DataTable("Orders");
                orders.Columns.Add("OrderID", typeof(int));
                orders.Columns.Add("CustomerName", typeof(string));
                orders.Rows.Add(1001, "Alice");
                orders.Rows.Add(1002, "Bob");
                orders.Rows.Add(1003, "Charlie");
                dataSet.Tables.Add(orders);

                // Detail table: Details (order lines)
                DataTable details = new DataTable("Details");
                details.Columns.Add("OrderID", typeof(int));
                details.Columns.Add("Product", typeof(string));
                details.Columns.Add("Quantity", typeof(int));
                details.Rows.Add(1001, "Apple", 5);
                details.Rows.Add(1001, "Banana", 3);
                details.Rows.Add(1002, "Laptop", 1);
                details.Rows.Add(1002, "Mouse", 2);
                details.Rows.Add(1003, "Book", 4);
                details.Rows.Add(1003, "Pen", 10);
                dataSet.Tables.Add(details);

                // Define relation between master and detail
                dataSet.Relations.Add("OrderDetails",
                    orders.Columns["OrderID"],
                    details.Columns["OrderID"]);

                // ------------------------------------------------------------
                // 2. Build a template workbook that contains smart markers
                // ------------------------------------------------------------
                Workbook template = new Workbook();
                Worksheet ws = template.Worksheets[0];
                ws.Name = "Template";

                // --- Sheet break marker: start a new sheet for each Order group ---
                // The "?Sheet" suffix tells Aspose.Cells to create a new worksheet per group.
                ws.Cells["A1"].PutValue("&=Orders.Start?Sheet");

                // Master data (one row per order)
                ws.Cells["A2"].PutValue("Order ID:");
                ws.Cells["B2"].PutValue("&=Orders.OrderID");
                ws.Cells["A3"].PutValue("Customer:");
                ws.Cells["B3"].PutValue("&=Orders.CustomerName");

                // Header for detail rows
                ws.Cells["A5"].PutValue("Product");
                ws.Cells["B5"].PutValue("Quantity");

                // Detail group start
                ws.Cells["A6"].PutValue("&=Details.Start");
                ws.Cells["A6"].PutValue("&=Details.Product");
                ws.Cells["B6"].PutValue("&=Details.Quantity");
                // Detail group end
                ws.Cells["A7"].PutValue("&=Details.End");

                // ------------------------------------------------------------
                // 3. Process the template with WorkbookDesigner
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(template);
                designer.SetDataSource(dataSet);
                designer.Process();

                // ------------------------------------------------------------
                // 4. Save the result
                // ------------------------------------------------------------
                string outputPath = "GroupedOrders.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook generated successfully: {outputPath}");
                Console.WriteLine($"Worksheets created: {designer.Workbook.Worksheets.Count}");
                for (int i = 0; i < designer.Workbook.Worksheets.Count; i++)
                {
                    Console.WriteLine($"  - {designer.Workbook.Worksheets[i].Name}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
