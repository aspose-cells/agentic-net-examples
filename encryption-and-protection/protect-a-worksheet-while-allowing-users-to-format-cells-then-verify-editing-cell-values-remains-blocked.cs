using System;
using System.Drawing;
using Aspose.Cells;

namespace WorksheetProtectionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "ProtectedSheet";

                // Populate some sample data in cells A1:B3
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(20);

                // Configure protection options:
                // - Allow users to format cells (background color, font, etc.)
                // - Disallow editing cell contents
                Protection protection = sheet.Protection;
                protection.AllowFormattingCell = true;          // allow formatting
                protection.AllowFormattingColumn = true;        // optional, also allow column formatting
                protection.AllowFormattingRow = true;           // optional, also allow row formatting
                protection.AllowEditingContent = false;        // block editing of cell values
                protection.Password = "SecurePwd123";

                // Apply protection to the worksheet with the password
                sheet.Protect(ProtectionType.All, "SecurePwd123", null);

                Console.WriteLine("Worksheet protected. Formatting is allowed, editing content is blocked.");

                // -----------------------------------------------------------------
                // Verify that formatting a cell is allowed
                // -----------------------------------------------------------------
                try
                {
                    // Change background color of cell A2 (should succeed)
                    Style style = sheet.Cells["A2"].GetStyle();
                    style.ForegroundColor = Color.LightGreen;
                    style.Pattern = BackgroundType.Solid;
                    sheet.Cells["A2"].SetStyle(style);

                    Console.WriteLine("Cell formatting succeeded as expected.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Unexpected error while formatting cell: " + ex.Message);
                }

                // -----------------------------------------------------------------
                // Verify that editing a cell value is blocked
                // -----------------------------------------------------------------
                try
                {
                    // Attempt to change the value of a locked cell (should throw CellsException)
                    sheet.Cells["B2"].PutValue(999);
                    Console.WriteLine("ERROR: Cell value was changed despite protection.");
                }
                catch (CellsException cex)
                {
                    // Expected path: editing is blocked
                    Console.WriteLine("Cell editing blocked as expected. Exception: " + cex.Message);
                }
                catch (Exception ex)
                {
                    // Any other exception is also reported
                    Console.WriteLine("Unexpected exception while editing cell: " + ex.Message);
                }

                // Save the workbook to verify the protection in Excel
                string outputPath = "ProtectedWorksheet.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Open it in Excel to see protection in effect.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred: " + ex.Message);
            }
        }
    }
}