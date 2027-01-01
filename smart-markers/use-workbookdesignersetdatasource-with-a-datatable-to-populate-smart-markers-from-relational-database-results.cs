// Title: Populate Excel smart markers from a DataTable using WorkbookDesigner.SetDataSource in Aspose.Cells for .NET (C#)
// Common Searches: how to bind a DataTable to Aspose.Cells smart markers in C# | example of using Aspose.Cells designer to populate Excel rows from relational data | C# code for expanding rows with &= marker syntax in an Excel template | populate an XLSX file from in‑memory DataTable using Aspose.Cells | process smart markers after setting a DataTable as the data source in Aspose.Cells
// Tags: WorkbookDesigner SetDataSource DataTable | Aspose.Cells smart marker row expansion | C# Excel template data binding with DataTable | smart marker &= syntax Aspose.Cells | generate XLSX from relational data C#

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerDemo
{
    // The example creates an in‑memory DataTable named "Orders", adds sample rows, builds a new Workbook with header cells, inserts smart‑marker cells using the "&=Orders.ColumnName" syntax, binds the DataTable to a WorkbookDesigner via SetDataSource, processes the markers to repeat rows and fill values, saves the result as SmartMarkersOutput.xlsx, and prints a few populated rows to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare a DataTable that mimics relational database query results.
                DataTable ordersTable = new DataTable("Orders");
                ordersTable.Columns.Add("OrderID", typeof(int));
                ordersTable.Columns.Add("ProductName", typeof(string));
                ordersTable.Columns.Add("Quantity", typeof(int));
                ordersTable.Columns.Add("UnitPrice", typeof(decimal));

                // Sample rows – in a real scenario these would come from a DB query.
                ordersTable.Rows.Add(10248, "Queso Cabrales", 12, 14.00m);
                ordersTable.Rows.Add(10248, "Singaporean Hokkien Fried Mee", 10, 9.80m);
                ordersTable.Rows.Add(10249, "Mozzarella di Giovanni", 5, 34.80m);
                ordersTable.Rows.Add(10250, "Ravioli Angelo", 7, 19.50m);

                // 2. Create a workbook and place smart markers.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header row
                sheet.Cells["A1"].PutValue("Order ID");
                sheet.Cells["B1"].PutValue("Product");
                sheet.Cells["C1"].PutValue("Quantity");
                sheet.Cells["D1"].PutValue("Unit Price");

                // Smart marker rows – the marker syntax tells Aspose.Cells to repeat rows for each DataTable row.
                // The "&=" prefix indicates a smart marker; the table name must match the DataTable.TableName.
                sheet.Cells["A2"].PutValue("&=Orders.OrderID");
                sheet.Cells["B2"].PutValue("&=Orders.ProductName");
                sheet.Cells["C2"].PutValue("&=Orders.Quantity");
                sheet.Cells["D2"].PutValue("&=Orders.UnitPrice");

                // 3. Set up the WorkbookDesigner.
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = workbook
                };

                // 4. Bind the DataTable as the data source.
                // The TableName ("Orders") is used by the smart markers.
                designer.SetDataSource(ordersTable);

                // 5. Process the smart markers – this expands the rows and fills data.
                designer.Process();

                // 6. Save the populated workbook.
                string outputPath = "SmartMarkersOutput.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");

                // 7. Optional: display a few populated cells to verify.
                Console.WriteLine("Sample populated data:");
                for (int row = 1; row <= Math.Min(5, sheet.Cells.MaxDataRow); row++)
                {
                    Console.WriteLine(
                        $"Row {row + 1}: " +
                        $"{sheet.Cells[row, 0].StringValue}, " +
                        $"{sheet.Cells[row, 1].StringValue}, " +
                        $"{sheet.Cells[row, 2].StringValue}, " +
                        $"{sheet.Cells[row, 3].StringValue}");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing smart markers:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
