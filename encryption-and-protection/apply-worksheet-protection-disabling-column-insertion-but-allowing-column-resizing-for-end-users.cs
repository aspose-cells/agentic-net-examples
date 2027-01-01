using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetProtectionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input (optional) and output files
            string inputPath = "input.xlsx";
            string outputPath = "output_protected.xlsx";

            try
            {
                // Load an existing workbook if it exists; otherwise create a new one
                Workbook workbook = File.Exists(inputPath) ? new Workbook(inputPath) : new Workbook();

                // Access the first worksheet (you can change the index or name as needed)
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // OPTIONAL: Add some sample data so the file is not empty
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Oranges");
                sheet.Cells["B3"].PutValue(15);

                // ------------------------------------------------------------
                // Protect the worksheet
                // ------------------------------------------------------------
                // Protect the sheet with a password. Using ProtectionType.All sets a baseline
                // protection where all actions are disallowed; we will then enable the ones we want.
                sheet.Protect(ProtectionType.All, "SecretPassword", null);

                // ------------------------------------------------------------
                // Configure allowed actions while the sheet is protected
                // ------------------------------------------------------------
                // Disable column insertion
                sheet.Protection.AllowInsertingColumn = false;

                // Allow column resizing (this is considered formatting of columns)
                sheet.Protection.AllowFormattingColumn = true;

                // (Optional) You may also want to allow users to select unlocked cells
                sheet.Protection.AllowSelectingUnlockedCell = true;

                // ------------------------------------------------------------
                // Save the protected workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook has been saved to \"{outputPath}\" with the following protection settings:");
                Console.WriteLine($"  AllowInsertingColumn      : {sheet.Protection.AllowInsertingColumn}");
                Console.WriteLine($"  AllowFormattingColumn    : {sheet.Protection.AllowFormattingColumn}");
                Console.WriteLine($"  AllowSelectingUnlockedCell: {sheet.Protection.AllowSelectingUnlockedCell}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}