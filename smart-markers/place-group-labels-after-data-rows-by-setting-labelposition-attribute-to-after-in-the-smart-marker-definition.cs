// Title: Place a group label after data rows using LabelPosition=After in Aspose.Cells smart markers (C#)
// Common Searches: Aspose.Cells C# smart marker group label after rows example | how to use LabelPosition=After to render a group label after data in Excel | WorkbookDesigner set group label position after grouped rows C# | add trailing group label with smart markers in Aspose.Cells C# | group label placement after data rows Aspose.Cells smart markers tutorial
// Tags: LabelPosition=After attribute Aspose.Cells | smart markers group label after rows | WorkbookDesigner group label positioning | C# generate grouped Excel with smart markers | Aspose.Cells group label after data rows | Excel smart marker label placement C#

using System;
using System.Data;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace SmartMarkerGroupLabelAfterDemo
{
    // The example creates an in‑memory Excel template with smart markers, defines a group label row using the "&=Group1.Category,LabelPosition=After" syntax so the label appears after the grouped data rows, populates a DataTable with Category and Amount values, processes the template with WorkbookDesigner, and saves the result as GroupLabelAfter.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a template workbook that contains smart markers.
                // ------------------------------------------------------------
                Workbook templateWorkbook = new Workbook();
                Worksheet sheet = templateWorkbook.Worksheets[0];
                sheet.Name = "Template";

                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Amount");

                // Data row – this row will be repeated for each record in the group
                // Note: No "=" sign – this is a normal data row.
                sheet.Cells["A2"].PutValue("&Group1.Category");
                sheet.Cells["B2"].PutValue("&Group1.Amount");

                // Group label row – placed AFTER the data rows of the group
                // The "LabelPosition=After" attribute tells Aspose.Cells to render the label
                // after the group's data rows.
                sheet.Cells["A3"].PutValue("&=Group1.Category,LabelPosition=After");
                sheet.Cells["B3"].PutValue(""); // empty cell for the label row

                // ------------------------------------------------------------
                // 2. Prepare the data source (a DataTable with grouping column).
                // ------------------------------------------------------------
                DataTable dt = new DataTable("Group1");
                dt.Columns.Add("Category", typeof(string));
                dt.Columns.Add("Amount", typeof(double));

                // Sample data – two groups: "Fruits" and "Vegetables"
                dt.Rows.Add("Fruits", 120.5);
                dt.Rows.Add("Fruits", 85.0);
                dt.Rows.Add("Fruits", 60.75);
                dt.Rows.Add("Vegetables", 45.0);
                dt.Rows.Add("Vegetables", 30.25);
                dt.Rows.Add("Vegetables", 55.5);

                // ------------------------------------------------------------
                // 3. Use WorkbookDesigner to process the smart markers.
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner();
                // Load the template from the in‑memory workbook
                designer.Workbook = templateWorkbook;

                // Set the data source – the name of the DataTable must match the group name
                designer.SetDataSource(dt);

                // Process the smart markers
                designer.Process();

                // ------------------------------------------------------------
                // 4. Save the result.
                // ------------------------------------------------------------
                string outputPath = "GroupLabelAfter.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
