using System;
using Aspose.Cells;

namespace WorksheetProtectionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output Excel file
            const string outputPath = "ProtectedSelectionOnly.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate some sample data
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Oranges");
                sheet.Cells["B3"].PutValue(15);

                // Ensure the cells are locked (default state) – explicit for clarity
                Aspose.Cells.Range dataRange = sheet.Cells.CreateRange("A1:B3");
                Style lockedStyle = workbook.CreateStyle();
                lockedStyle.IsLocked = true;                     // Correct property name
                StyleFlag flag = new StyleFlag { Locked = true };
                dataRange.ApplyStyle(lockedStyle, flag);

                // Access the worksheet protection object
                Protection protection = sheet.Protection;

                // Allow users to select both locked and unlocked cells
                protection.AllowSelectingLockedCell = true;
                protection.AllowSelectingUnlockedCell = true;

                // Disallow editing of locked cells (default is false, set explicitly)
                protection.AllowEditingContent = false;

                // Apply protection with a password (optional, can be null or empty)
                const string password = "SecurePwd123";
                sheet.Protect(ProtectionType.All, password, null);

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Worksheet is protected: cell selection is allowed, editing is prevented.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the protected workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}