// Title: How to protect a specific worksheet in Aspose.Cells for .NET while allowing cell, row, and column formatting
// Common Searches: Aspose.Cells protect a single worksheet but keep cell formatting enabled in C# | C# set worksheet protection password and allow row formatting with Aspose.Cells | Enable worksheet protection with formatting permissions using Aspose.Cells .NET API | Allow editing of unlocked cells while protecting content in an Excel sheet with Aspose.Cells | Apply worksheet-level protection with AllowFormattingCell property in Aspose.Cells for .NET
// Tags: worksheet protection password Aspose.Cells | AllowFormattingCell property usage | protect sheet while allowing formatting Aspose.Cells | worksheet protection settings C# Aspose.Cells | Aspose.Cells worksheet protection API

using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetProtectionDemo
{
    // The example loads or creates an Excel workbook, selects a worksheet by name (or falls back to the first sheet), configures its Protection object to block editing of locked cells while permitting cell, row, and column formatting, enables selection of both locked and unlocked cells, applies a password with sheet.Protect using ProtectionType.All, and saves the protected file as XLSX.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load an existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "ProtectedSheet";

                    // Populate some sample data
                    ws.Cells["A1"].PutValue("ID");
                    ws.Cells["B1"].PutValue("Name");
                    ws.Cells["A2"].PutValue(1);
                    ws.Cells["B2"].PutValue("Alice");
                    ws.Cells["A3"].PutValue(2);
                    ws.Cells["B3"].PutValue("Bob");
                }

                // Choose the worksheet to protect (by name or index)
                Worksheet sheet = workbook.Worksheets["ProtectedSheet"];
                if (sheet == null)
                {
                    // Fallback to the first worksheet if the named one does not exist
                    sheet = workbook.Worksheets[0];
                    Console.WriteLine($"Worksheet \"ProtectedSheet\" not found. Using worksheet \"{sheet.Name}\" instead.");
                }
                else
                {
                    Console.WriteLine($"Protecting worksheet \"{sheet.Name}\".");
                }

                // Access the protection object
                Protection protection = sheet.Protection;

                // Set protection options:
                // - Disallow editing of locked cells
                // - Allow formatting of cells, rows, and columns
                protection.AllowEditingContent = false;          // Prevent editing of locked cells
                protection.AllowFormattingCell = true;           // Allow cell formatting
                protection.AllowFormattingRow = true;            // Allow row formatting
                protection.AllowFormattingColumn = true;         // Allow column formatting

                // Optional: allow selecting unlocked cells (helps navigation)
                protection.AllowSelectingUnlockedCell = true;
                protection.AllowSelectingLockedCell = true;

                // Define a password for the protection
                string password = "SecurePass123";

                // Apply protection to the worksheet with the password
                // Using the overload that accepts oldPassword as null because the sheet is not yet protected
                sheet.Protect(ProtectionType.All, password, null);

                // Save the protected workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                Console.WriteLine("Protection settings applied:");
                Console.WriteLine($"  AllowEditingContent      : {protection.AllowEditingContent}");
                Console.WriteLine($"  AllowFormattingCell      : {protection.AllowFormattingCell}");
                Console.WriteLine($"  AllowFormattingRow       : {protection.AllowFormattingRow}");
                Console.WriteLine($"  AllowFormattingColumn    : {protection.AllowFormattingColumn}");
                Console.WriteLine($"  Password set (hashed)    : {protection.IsProtectedWithPassword}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Ensure resources are released
                if (workbook != null)
                {
                    workbook.Dispose();
                }
            }
        }
    }
}
