using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetProtectionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "ProtectedWorkbook.xlsx";
            string outputPath = "ModifiedAndReprotectedWorkbook.xlsx";

            // The password that was originally used to protect the worksheet.
            // In a real scenario this would be obtained securely (e.g., from a vault).
            string originalPassword = "MySecretPwd";

            // Load the workbook
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Assume we work with the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Console.WriteLine($"Processing worksheet: {sheet.Name}");

            // Capture the current protection options before unprotecting
            // (These are the options that were set when the sheet was protected)
            var originalProtection = sheet.Protection;
            bool allowDeletingColumn = originalProtection.AllowDeletingColumn;
            bool allowDeletingRow = originalProtection.AllowDeletingRow;
            bool allowFormattingCell = originalProtection.AllowFormattingCell;
            bool allowFormattingColumn = originalProtection.AllowFormattingColumn;
            bool allowFormattingRow = originalProtection.AllowFormattingRow;
            bool allowInsertingColumn = originalProtection.AllowInsertingColumn;
            bool allowInsertingRow = originalProtection.AllowInsertingRow;
            bool allowInsertingHyperlink = originalProtection.AllowInsertingHyperlink;
            bool allowSorting = originalProtection.AllowSorting;
            bool allowFiltering = originalProtection.AllowFiltering;
            bool allowUsingPivotTable = originalProtection.AllowUsingPivotTable;

            // Unprotect the worksheet using the known password
            try
            {
                sheet.Unprotect(originalPassword);
                Console.WriteLine("Worksheet successfully unprotected.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to unprotect worksheet: {ex.Message}");
                return;
            }

            // Modify some cell values
            try
            {
                sheet.Cells["A1"].PutValue("Updated Header");
                sheet.Cells["B2"].PutValue(DateTime.Now);
                sheet.Cells["C3"].PutValue(12345);
                Console.WriteLine("Cell values updated.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while modifying cells: {ex.Message}");
                // Continue – the sheet can still be re‑protected
            }

            // Re‑protect the worksheet with the original password and the captured options
            try
            {
                // Protect with all protection types; we will later set the fine‑grained options
                sheet.Protect(ProtectionType.All, originalPassword, null);

                // Restore the original fine‑grained options
                sheet.Protection.AllowDeletingColumn = allowDeletingColumn;
                sheet.Protection.AllowDeletingRow = allowDeletingRow;
                sheet.Protection.AllowFormattingCell = allowFormattingCell;
                sheet.Protection.AllowFormattingColumn = allowFormattingColumn;
                sheet.Protection.AllowFormattingRow = allowFormattingRow;
                sheet.Protection.AllowInsertingColumn = allowInsertingColumn;
                sheet.Protection.AllowInsertingRow = allowInsertingRow;
                sheet.Protection.AllowInsertingHyperlink = allowInsertingHyperlink;
                sheet.Protection.AllowSorting = allowSorting;
                sheet.Protection.AllowFiltering = allowFiltering;
                sheet.Protection.AllowUsingPivotTable = allowUsingPivotTable;

                Console.WriteLine("Worksheet re‑protected with original password and options.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to re‑protect worksheet: {ex.Message}");
                // Even if re‑protection fails, attempt to save the modified file in an unprotected state
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}