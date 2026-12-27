// Title: How to unprotect an Excel workbook’s structure, rename a worksheet, and protect it again with a new password using Aspose.Cells for .NET (C#)
// Common Searches: C# code to remove workbook structure protection, rename a sheet, and set a new password with Aspose.Cells | Aspose.Cells .NET unprotect workbook structure then rename worksheet | Change Excel workbook structure password programmatically using Aspose.Cells in C# | Rename first worksheet after unprotecting workbook structure with Aspose.Cells | Protect only workbook structure with new password using Aspose.Cells API
// Tags: Aspose.Cells unprotect workbook structure C# | Aspose.Cells rename worksheet programmatically | Aspose.Cells protect workbook structure password | Aspose.Cells workbook protection sequence | Aspose.Cells modify sheet name after unprotect

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookStructureProtectionDemo
{
    // The example loads an XLSX file, detects if its structure is protected, unprotects it using the old password, renames the first worksheet to a unique name, reapplies structure protection with a new password, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Old and new passwords for workbook structure protection
            const string oldPassword = "oldPassword123";
            const string newPassword = "newPassword456";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // 1. Unprotect the workbook structure (if it is protected)
                // ------------------------------------------------------------
                // The Unprotect method throws no exception if the password is wrong,
                // it simply leaves the workbook protected. Therefore we check the
                // protection status before and after the call.
                bool wasProtected = workbook.Settings.ProtectionType == ProtectionType.Structure ||
                                     workbook.Settings.ProtectionType == ProtectionType.All;

                if (wasProtected)
                {
                    Console.WriteLine("Workbook is protected. Attempting to unprotect with the old password...");
                    workbook.Unprotect(oldPassword);

                    // Verify that the protection was removed
                    if (workbook.Settings.ProtectionType == ProtectionType.None ||
                        workbook.Settings.ProtectionType == ProtectionType.None)
                    {
                        Console.WriteLine("Workbook successfully unprotected.");
                    }
                    else
                    {
                        Console.WriteLine("Failed to unprotect the workbook. The provided password may be incorrect.");
                        return;
                    }
                }
                else
                {
                    Console.WriteLine("Workbook is not protected. No need to unprotect.");
                }

                // ------------------------------------------------------------
                // 2. Rename a worksheet
                // ------------------------------------------------------------
                // For demonstration we rename the first worksheet.
                // Ensure that the workbook contains at least one worksheet.
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: The workbook does not contain any worksheets.");
                    return;
                }

                Worksheet sheetToRename = workbook.Worksheets[0];
                string originalName = sheetToRename.Name;
                string newSheetName = "RenamedSheet";

                // Worksheet names must be unique and cannot exceed 31 characters.
                if (workbook.Worksheets.Any(ws => ws.Name.Equals(newSheetName, StringComparison.OrdinalIgnoreCase)))
                {
                    Console.WriteLine($"Error: A worksheet named \"{newSheetName}\" already exists.");
                    return;
                }

                sheetToRename.Name = newSheetName;
                Console.WriteLine($"Worksheet \"{originalName}\" renamed to \"{newSheetName}\".");

                // ------------------------------------------------------------
                // 3. Re‑apply structure protection with a new password
                // ------------------------------------------------------------
                // Protect only the workbook structure (not windows) using the new password.
                // The Protect method on Workbook accepts a ProtectionType and a password.
                workbook.Protect(ProtectionType.Structure, newPassword);
                Console.WriteLine($"Workbook structure protected with new password \"{newPassword}\".");

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
