// Title: Generate a master‑detail Excel file with a parent smart marker above a child range using Aspose.Cells WorkbookDesigner in C#
// Common Searches: Aspose.Cells C# master‑detail report using smart markers with parent marker above child range | How to use WorkbookDesigner to create hierarchical Excel from DataSet relations in .NET | C# example of grouping orders and order details in Excel with Aspose.Cells smart markers | Create a parent smart marker before child markers for master‑detail output in Aspose.Cells | Generate Excel workbook from DataSet without a physical template using Aspose.Cells smart markers
// Tags: WorkbookDesigner master‑detail smart markers | Aspose.Cells parent smart marker above child range | C# generate Excel from DataSet relations | smart markers hierarchical data Excel | in‑memory Excel template Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

// The sample creates a DataSet with Orders and OrderDetails tables linked by a relation, builds an in‑memory Excel template where a parent smart marker is placed above a child smart‑marker range, processes the template with WorkbookDesigner to expand the markers according to the DataSet hierarchy, and saves the resulting master‑detail workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Prepare master‑detail data in a DataSet
            DataSet ds = new DataSet();

            // Master table: Orders
            DataTable orders = new DataTable("Orders");
            orders.Columns.Add("OrderID", typeof(int));
            orders.Columns.Add("OrderDate", typeof(DateTime));
            orders.Rows.Add(1001, new DateTime(2023, 1, 15));
            orders.Rows.Add(1002, new DateTime(2023, 2, 20));
            orders.Rows.Add(1003, new DateTime(2023, 3, 5));
            ds.Tables.Add(orders);

            // Detail table: OrderDetails
            DataTable details = new DataTable("OrderDetails");
            details.Columns.Add("OrderID", typeof(int));
            details.Columns.Add("Product", typeof(string));
            details.Columns.Add("Quantity", typeof(int));
            details.Rows.Add(1001, "Apple", 10);
            details.Rows.Add(1001, "Banana", 5);
            details.Rows.Add(1002, "Orange", 8);
            details.Rows.Add(1002, "Grapes", 12);
            details.Rows.Add(1003, "Mango", 7);
            ds.Tables.Add(details);

            // Define relation between master and detail
            DataRelation rel = new DataRelation(
                "Orders_Details",
                orders.Columns["OrderID"],
                details.Columns["OrderID"]);
            ds.Relations.Add(rel);

            // 2. Build a template workbook with smart markers
            Workbook templateWb = new Workbook();
            Worksheet ws = templateWb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header for master data
            cells["A1"].PutValue("Order ID");
            cells["B1"].PutValue("Order Date");

            // Parent smart marker (master) placed above the child range
            cells["A2"].PutValue("&=Orders.OrderID");
            cells["B2"].PutValue("&=Orders.OrderDate");

            // Blank row for visual separation
            cells["A3"].PutValue(string.Empty);

            // Header for detail data
            cells["A4"].PutValue("Product");
            cells["B4"].PutValue("Quantity");

            // Child smart markers (detail) – a range that will repeat for each master row
            cells["A5"].PutValue("&=Orders.OrderDetails.Product");
            cells["B5"].PutValue("&=Orders.OrderDetails.Quantity");

            // 3. Save the template to a memory stream (no physical file needed)
            using (MemoryStream templateStream = new MemoryStream())
            {
                templateWb.Save(templateStream, SaveFormat.Xlsx);
                templateStream.Position = 0; // reset for reading

                // 4. Load the template into WorkbookDesigner and process the smart markers
                WorkbookDesigner designer = new WorkbookDesigner();
                designer.Workbook = new Workbook(templateStream);
                designer.SetDataSource(ds);
                designer.Process();

                // 5. Save the resulting workbook
                string outputPath = Path.Combine(Environment.CurrentDirectory, "MasterDetailOutput.xlsx");
                try
                {
                    // Ensure the directory exists
                    string outputDir = Path.GetDirectoryName(outputPath);
                    if (!Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Master‑detail workbook generated successfully at: {outputPath}");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Failed to save the workbook:");
                    Console.WriteLine(saveEx.Message);
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while generating the master‑detail workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
