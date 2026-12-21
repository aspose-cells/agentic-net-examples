// Title: Insert blank rows between grouped records using (group:normal,skip:1) in Aspose.Cells smart markers (C#)
// Common Searches: C# Aspose.Cells smart marker group:normal skip:1 to add empty rows between categories | How to insert separator rows after each group in an Excel report with Aspose.Cells WorkbookDesigner | Group DataTable rows with a blank line between groups using Aspose.Cells smart markers | Aspose.Cells smart marker syntax for grouping and skipping rows in .NET | Create Excel report with blank rows between grouped sections using Aspose.Cells
// Tags: smart marker grouping blank rows Aspose.Cells | WorkbookDesigner group normal skip option C# | Excel template separator rows Aspose.Cells | DataTable export grouped sections Aspose.Cells | group:normal skip:1 syntax Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace SmartMarkerGroupingDemo
{
    // The example builds a DataTable of products, defines an Excel template with smart markers that use the (group:normal,skip:1) option to group rows by Category and insert a blank row after each group, processes the template with WorkbookDesigner, and saves the resulting workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Prepare sample data (DataTable) to be merged into the template
                // ------------------------------------------------------------
                DataTable dt = new DataTable("Products");
                dt.Columns.Add("Category", typeof(string));
                dt.Columns.Add("Product", typeof(string));
                dt.Columns.Add("Price", typeof(double));

                // Category A
                dt.Rows.Add("Beverages", "Tea", 1.20);
                dt.Rows.Add("Beverages", "Coffee", 2.50);
                dt.Rows.Add("Beverages", "Juice", 3.00);

                // Category B
                dt.Rows.Add("Snacks", "Chips", 1.00);
                dt.Rows.Add("Snacks", "Cookies", 1.50);
                dt.Rows.Add("Snacks", "Nuts", 2.20);

                // Category C
                dt.Rows.Add("Desserts", "Cake", 4.00);
                dt.Rows.Add("Desserts", "Ice Cream", 3.50);
                dt.Rows.Add("Desserts", "Pie", 3.80);

                // ------------------------------------------------------------
                // 2. Create a workbook that will act as the Smart Marker template
                // ------------------------------------------------------------
                Workbook templateWorkbook = new Workbook();
                Worksheet sheet = templateWorkbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Price");

                // Smart marker row (starting at row 2)
                // The (group:normal,skip:1) option tells Aspose.Cells to group by Category,
                // insert a blank row after each group, and keep the normal processing order.
                cells["A2"].PutValue("&=Category(group:normal,skip:1)");
                cells["B2"].PutValue("&=Product");
                cells["C2"].PutValue("&=Price");

                // ------------------------------------------------------------
                // 3. Process the Smart Markers using WorkbookDesigner
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);
                designer.SetDataSource(dt);
                designer.Process(); // This expands the smart markers and inserts blank rows between groups

                // ------------------------------------------------------------
                // 4. Save the result workbook
                // ------------------------------------------------------------
                string outputPath = "SmartMarker_Grouping_Output.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Smart marker processing completed successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be reported here.
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
