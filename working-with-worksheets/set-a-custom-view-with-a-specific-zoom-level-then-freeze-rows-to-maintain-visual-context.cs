using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCustomViewAndFreeze
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Optional: set license if you have one.
                // var license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Populate some sample data so the effect of zoom and freeze can be seen
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");
                for (int i = 2; i <= 20; i++)
                {
                    sheet.Cells[$"A{i}"].PutValue($"Product {i - 1}");
                    sheet.Cells[$"B{i}"].PutValue(i * 2);
                    sheet.Cells[$"C{i}"].PutValue(i * 1.5);
                }

                // Set a custom view: adjust the zoom level (percentage)
                // Valid range is 10 to 400. Here we set it to 150%
                sheet.Zoom = 150;
                Console.WriteLine($"Worksheet zoom set to {sheet.Zoom}%.");

                // Freeze rows to keep the header visible while scrolling.
                // Freeze the top two rows (rows 1 and 2). The cell name "A3" means the
                // freeze line will be just above row 3, i.e., rows 1‑2 are frozen.
                // The third parameter (freezedRows) is the number of rows to keep visible
                // in the top pane, and the fourth parameter (freezedColumns) is the number
                // of columns to keep visible in the left pane. We freeze only rows here.
                sheet.FreezePanes("A3", 2, 0);
                Console.WriteLine("Rows 1‑2 have been frozen.");

                // Save the workbook to disk
                string outputPath = Path.Combine(Environment.CurrentDirectory, "CustomViewFreezeDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}