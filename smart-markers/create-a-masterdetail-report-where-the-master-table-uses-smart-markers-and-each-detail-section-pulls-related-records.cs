// Title: Create a master‑detail Excel report with Aspose.Cells smart markers in C#
// Common Searches: c# generate master detail Excel report using Aspose.Cells smart markers | aspnet create master‑detail report from DataSet with WorkbookDesigner | aspose.cells smart markers for nested tables in Excel | how to link master and detail tables in an Aspose.Cells template | expand detail rows for each master record using Aspose.Cells
// Tags: Aspose.Cells WorkbookDesigner master‑detail | smart markers DataSet Excel generation | C# Excel report template related tables | master‑detail smart marker row expansion | Excel export Orders OrderDetails Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

// The example builds a DataSet with Orders and OrderDetails tables linked by a relation, designs an Excel template that contains smart‑marker placeholders for both master and detail rows, processes the template with WorkbookDesigner to automatically expand rows and replace markers, and saves the resulting master‑detail report as an .xlsx file.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Prepare master‑detail data in a DataSet
            // ------------------------------------------------------------
            DataSet ds = new DataSet();

            // Master table: Orders
            DataTable orders = new DataTable("Orders");
            orders.Columns.Add("OrderID", typeof(int));
            orders.Columns.Add("CustomerName", typeof(string));
            orders.Columns.Add("OrderDate", typeof(DateTime));
            orders.Rows.Add(1, "Alice", new DateTime(2023, 1, 10));
            orders.Rows.Add(2, "Bob",   new DateTime(2023, 2, 5));
            ds.Tables.Add(orders);

            // Detail table: OrderDetails
            DataTable details = new DataTable("OrderDetails");
            details.Columns.Add("OrderID", typeof(int));
            details.Columns.Add("Product", typeof(string));
            details.Columns.Add("Quantity", typeof(int));
            details.Columns.Add("UnitPrice", typeof(double));
            details.Rows.Add(1, "Apple",  10, 0.5);
            details.Rows.Add(1, "Banana", 5,  0.3);
            details.Rows.Add(2, "Orange", 8,  0.4);
            details.Rows.Add(2, "Grapes", 12, 0.6);
            ds.Tables.Add(details);

            // Relation linking master to detail
            ds.Relations.Add("Orders_Details",
                orders.Columns["OrderID"],
                details.Columns["OrderID"]);

            // ------------------------------------------------------------
            // 2. Build a template workbook that contains smart markers
            // ------------------------------------------------------------
            Workbook templateWb = new Workbook();
            Worksheet ws = templateWb.Worksheets[0];
            Cells cells = ws.Cells;

            // Report title
            cells["A1"].PutValue("Order Report");
            cells["A2"].PutValue("Generated on:");
            cells["B2"].PutValue(DateTime.Now);

            // ----- Master table header -----
            cells["A4"].PutValue("Order ID");
            cells["B4"].PutValue("Customer");
            cells["C4"].PutValue("Date");

            // ----- Master smart‑marker row (repeated for each order) -----
            cells["A5"].PutValue("&=Orders.OrderID");
            cells["B5"].PutValue("&=Orders.CustomerName");
            cells["C5"].PutValue("&=Orders.OrderDate");

            // ----- Detail table header (appears under each master row) -----
            cells["A6"].PutValue("Product");
            cells["B6"].PutValue("Quantity");
            cells["C6"].PutValue("Unit Price");
            cells["D6"].PutValue("Total");

            // ----- Detail smart‑marker row (repeated for each related detail) -----
            cells["A7"].PutValue("&=OrderDetails.Product");
            cells["B7"].PutValue("&=OrderDetails.Quantity");
            cells["C7"].PutValue("&=OrderDetails.UnitPrice");
            // Total = Quantity * UnitPrice (uses the same row's cells)
            cells["D7"].Formula = "=B7*C7";

            // ------------------------------------------------------------
            // 3. Process the template with WorkbookDesigner
            // ------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner();
            designer.Workbook = templateWb;
            designer.SetDataSource(ds);
            designer.Process(); // Smart markers are replaced and rows are expanded

            // ------------------------------------------------------------
            // 4. Save the generated report
            // ------------------------------------------------------------
            string outputPath = "MasterDetailReport.xlsx";
            designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Master‑detail report generated successfully: {Path.GetFullPath(outputPath)}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while generating the master‑detail report:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
