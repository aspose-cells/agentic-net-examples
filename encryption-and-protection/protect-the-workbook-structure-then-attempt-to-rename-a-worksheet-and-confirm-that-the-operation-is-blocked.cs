// Title: Protect Excel workbook structure and block worksheet renaming using Aspose.Cells for .NET (C#)
// Common Searches: C# code to protect Excel workbook structure with Aspose.Cells and stop sheet renaming | Aspose.Cells workbook.Protect structure example preventing worksheet rename | how to catch exception when renaming a protected worksheet in Aspose.Cells C# | verify worksheet name remains unchanged after applying structure protection in Aspose.Cells
// Tags: workbook structure protection Aspose.Cells | prevent worksheet rename C# Aspose.Cells | Aspose.Cells Protect method with password | exception handling for protected worksheet operations | save protected Excel workbook using Aspose.Cells | verify worksheet name after protection Aspose.Cells

using System;
using Aspose.Cells;

namespace WorkbookStructureProtectionDemo
{
    // The sample creates a new Workbook, names the first worksheet, applies structure protection with a password via workbook.Protect, then attempts to rename the sheet. An exception is caught to demonstrate that the rename is blocked, the final worksheet name is verified, and the protected workbook is saved.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            const string outputPath = "ProtectedWorkbook.xlsx";

            // 1. Create a new workbook with a default worksheet
            Workbook workbook = new Workbook();

            // Ensure there is at least one worksheet to work with
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "OriginalSheet";

            Console.WriteLine($"Initial worksheet name: {sheet.Name}");

            // 2. Protect the workbook structure with a password
            // ProtectionType.Structure prevents adding, deleting, renaming, moving worksheets
            const string workbookPassword = "SecretPwd123";
            workbook.Protect(ProtectionType.Structure, workbookPassword);
            Console.WriteLine("Workbook structure protected.");

            // 3. Attempt to rename the worksheet while the workbook is protected
            bool renameSucceeded = false;
            try
            {
                sheet.Name = "RenamedSheet";
                // If no exception, force a save to see if rename persists
                workbook.Save(outputPath);
                renameSucceeded = true;
            }
            catch (Exception ex)
            {
                // Aspose.Cells throws an exception when a protected operation is attempted
                Console.WriteLine($"Rename operation blocked: {ex.Message}");
            }

            // 4. Verify whether the rename actually took place
            string finalName = sheet.Name;
            if (renameSucceeded && finalName == "RenamedSheet")
            {
                Console.WriteLine("Unexpected: worksheet was renamed despite protection.");
            }
            else
            {
                Console.WriteLine($"Worksheet name after rename attempt: {finalName}");
                Console.WriteLine("Rename was correctly blocked by workbook structure protection.");
            }

            // 5. Save the workbook (the name will be the original one)
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
