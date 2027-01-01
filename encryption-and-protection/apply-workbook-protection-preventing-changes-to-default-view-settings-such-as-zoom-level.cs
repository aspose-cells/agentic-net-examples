// Title: How to protect workbook view settings (zoom level) with a password using Aspose.Cells for .NET
// Common Searches: Aspose.Cells protect workbook windows view settings C# example | prevent users from changing worksheet zoom in Excel with Aspose.Cells | C# code to lock Excel workbook view options using a password | Workbook.Protect with ProtectionType.Windows tutorial Aspose.Cells | save Excel file with protected view settings using Aspose.Cells .NET
// Tags: Workbook.Protect ProtectionType.Windows C# | password protect Excel view settings | lock worksheet zoom Aspose.Cells | save protected workbook Xlsx | Aspose.Cells workbook windows protection

using System;
using Aspose.Cells;

namespace WorkbookProtectionDemo
{
    // The example creates a new Workbook, sets the first worksheet's zoom to 150%, and then calls Workbook.Protect with ProtectionType.Windows and a password to lock view settings. After protection, attempting to change the zoom throws an exception, confirming the setting is locked. The protected workbook is saved as 'ProtectedWorkbook.xlsx'.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "ProtectedWorkbook.xlsx";

            try
            {
                // 1. Create a new workbook.
                Workbook workbook = new Workbook();

                // 2. Set a view setting (zoom) that we want to protect.
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Zoom = 150; // 150% zoom
                Console.WriteLine($"Initial zoom set to {sheet.Zoom}%.");

                // 3. Protect workbook windows (view settings) with a password.
                //    Workbook.Protect overload accepts only two parameters.
                const string password = "SecurePwd123";
                workbook.Protect(ProtectionType.Windows, password);
                Console.WriteLine("Workbook windows have been protected.");

                // 4. Attempt to modify the zoom after protection to show that it is blocked.
                try
                {
                    sheet.Zoom = 100; // Attempt to revert to 100%
                    Console.WriteLine("Zoom changed after protection (unexpected).");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Expected error when changing zoom after protection: {ex.Message}");
                }

                // 5. Save the protected workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
