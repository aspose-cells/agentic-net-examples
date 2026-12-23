using System;
using System.IO;
using Aspose.Cells;

namespace UnprotectAndUpdateFormula
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "protected.xlsx";
            const string outputPath = "updated.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Access the first worksheet (or change the index/name as required)
                Worksheet worksheet = workbook.Worksheets[0];

                // Capture current protection options
                Protection protection = worksheet.Protection;

                bool allowFormattingCell = protection.AllowFormattingCell;
                bool allowFormattingColumn = protection.AllowFormattingColumn;
                bool allowFormattingRow = protection.AllowFormattingRow;
                bool allowInsertingColumn = protection.AllowInsertingColumn;
                bool allowInsertingRow = protection.AllowInsertingRow;
                bool allowInsertingHyperlink = protection.AllowInsertingHyperlink;
                bool allowDeletingColumn = protection.AllowDeletingColumn;
                bool allowDeletingRow = protection.AllowDeletingRow;
                bool allowSorting = protection.AllowSorting;
                bool allowFiltering = protection.AllowFiltering;
                bool allowUsingPivotTable = protection.AllowUsingPivotTable;

                // Ask for the worksheet password (if any)
                Console.Write("Enter worksheet password (press Enter if none): ");
                string password = Console.ReadLine() ?? string.Empty;

                // Unprotect the worksheet
                if (string.IsNullOrEmpty(password))
                {
                    worksheet.Unprotect();
                }
                else
                {
                    worksheet.Unprotect(password);
                }

                // Update the cell formula (example: set B2 to sum of A1:A10)
                Cell targetCell = worksheet.Cells["B2"];
                targetCell.Formula = "=SUM(A1:A10)";

                // Restore the previously captured protection options
                protection.AllowFormattingCell = allowFormattingCell;
                protection.AllowFormattingColumn = allowFormattingColumn;
                protection.AllowFormattingRow = allowFormattingRow;
                protection.AllowInsertingColumn = allowInsertingColumn;
                protection.AllowInsertingRow = allowInsertingRow;
                protection.AllowInsertingHyperlink = allowInsertingHyperlink;
                protection.AllowDeletingColumn = allowDeletingColumn;
                protection.AllowDeletingRow = allowDeletingRow;
                protection.AllowSorting = allowSorting;
                protection.AllowFiltering = allowFiltering;
                protection.AllowUsingPivotTable = allowUsingPivotTable;

                // Re‑protect the worksheet with the same password (if any)
                if (string.IsNullOrEmpty(password))
                {
                    worksheet.Protect(ProtectionType.All);
                }
                else
                {
                    worksheet.Protect(ProtectionType.All, password, null);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}