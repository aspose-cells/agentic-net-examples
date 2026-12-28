using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace FormulaReferenceChecker
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook (will be created if it does not exist)
            string workbookPath = "SampleWorkbook.xlsx";

            // Create a sample workbook if it does not exist
            if (!System.IO.File.Exists(workbookPath))
            {
                CreateSampleWorkbook(workbookPath);
                Console.WriteLine($"Sample workbook created at '{workbookPath}'.");
            }

            // Load the workbook
            Workbook workbook = new Workbook(workbookPath);
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Capture all cells that contain formulas before any deletion
            // ------------------------------------------------------------
            var formulaCells = new List<Cell>();
            foreach (Cell cell in sheet.Cells)
            {
                if (!string.IsNullOrEmpty(cell.Formula))
                {
                    formulaCells.Add(cell);
                }
            }

            Console.WriteLine("\n--- Formulas before row deletion ---");
            foreach (var cell in formulaCells)
            {
                Console.WriteLine($"{cell.Name}: {cell.Formula}");
            }

            // ------------------------------------------------------------
            // 2. Delete a specific row range (for demo we delete row 3)
            // ------------------------------------------------------------
            int deleteStartRow = 2; // zero‑based index (row 3 in Excel)
            int deleteRowCount = 1; // delete one row
            sheet.Cells.DeleteRows(deleteStartRow, deleteRowCount);
            Console.WriteLine($"\nDeleted row(s) starting at Excel row {deleteStartRow + 1} (count = {deleteRowCount}).");

            // Re‑calculate formulas after deletion
            workbook.CalculateFormula();

            // ------------------------------------------------------------
            // 3. Identify formulas that now contain #REF! errors
            // ------------------------------------------------------------
            Console.WriteLine("\n--- Formulas after row deletion (checking for errors) ---");
            foreach (var cell in formulaCells)
            {
                // After deletion the cell object may have moved; retrieve the cell by its address
                Cell updatedCell = sheet.Cells[cell.Name];
                string currentValue = updatedCell.Value?.ToString() ?? string.Empty;
                string currentFormula = updatedCell.Formula ?? string.Empty;

                bool hasRefError = currentValue.Equals("#REF!", StringComparison.OrdinalIgnoreCase) ||
                                   currentFormula.Contains("#REF!", StringComparison.OrdinalIgnoreCase);

                if (hasRefError)
                {
                    Console.WriteLine($"{updatedCell.Name}: ERROR detected (#{currentValue})");
                    string suggestion = GenerateCorrectionSuggestion(cell.Formula, deleteStartRow + 1, deleteRowCount);
                    Console.WriteLine($"  Original Formula : {cell.Formula}");
                    Console.WriteLine($"  Suggested Formula: {suggestion}");
                }
                else
                {
                    Console.WriteLine($"{updatedCell.Name}: OK (Formula = {currentFormula})");
                }
            }

            // ------------------------------------------------------------
            // 4. (Optional) Save the workbook with corrected formulas
            // ------------------------------------------------------------
            // Uncomment the following lines if you want to apply the suggestions automatically.
            /*
            foreach (var cell in formulaCells)
            {
                Cell updatedCell = sheet.Cells[cell.Name];
                string currentFormula = updatedCell.Formula ?? string.Empty;
                if (currentFormula.Contains("#REF!"))
                {
                    string corrected = GenerateCorrectionSuggestion(cell.Formula, deleteStartRow + 1, deleteRowCount);
                    updatedCell.Formula = corrected;
                }
            }
            workbook.Save("CorrectedWorkbook.xlsx");
            Console.WriteLine("\nWorkbook saved as 'CorrectedWorkbook.xlsx' with suggested corrections applied.");
            */
        }

        /// <summary>
        /// Creates a simple workbook with data and formulas that reference the row to be deleted.
        /// </summary>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some data
            ws.Cells["A1"].PutValue("Item");
            ws.Cells["B1"].PutValue("Qty");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(20);
            ws.Cells["A4"].PutValue("Cherry");
            ws.Cells["B4"].PutValue(30);

            // Formula that references row 3 (which we will delete later)
            ws.Cells["C2"].Formula = "=B3*2"; // references B3 (Banana qty)
            ws.Cells["C3"].Formula = "=SUM(B2:B4)"; // range includes the row to be deleted

            wb.Save(path);
        }

        /// <summary>
        /// Generates a corrected formula by adjusting row numbers that fall after the deleted rows.
        /// References that fall inside the deleted range are removed (resulting in an empty string).
        /// </summary>
        /// <param name="originalFormula">The original formula string.</param>
        /// <param name="deletedRowStart">Excel row number where deletion starts (1‑based).</param>
        /// <param name="deletedRowCount">Number of rows deleted.</param>
        /// <returns>A corrected formula string.</returns>
        private static string GenerateCorrectionSuggestion(string originalFormula, int deletedRowStart, int deletedRowCount)
        {
            // Regular expression to find cell references (e.g., A1, $B$3, C$5, $D6)
            // It captures optional $ before column, column letters, optional $ before row, and row numbers.
            string pattern = @"(\$?[A-Z]+)(\$?)(\d+)";
            return Regex.Replace(originalFormula, pattern, match =>
            {
                string columnPart = match.Groups[1].Value; // column with optional $
                string rowDollar = match.Groups[2].Value; // $ before row (if any)
                int rowNumber = int.Parse(match.Groups[3].Value);

                // Determine if the reference is inside the deleted rows
                if (rowNumber >= deletedRowStart && rowNumber < deletedRowStart + deletedRowCount)
                {
                    // Reference points to a deleted row – we cannot guess the correct address.
                    // Return a placeholder indicating manual review is needed.
                    return "#REF!";
                }

                // If the reference is after the deleted block, shift it up by the number of rows removed.
                if (rowNumber >= deletedRowStart + deletedRowCount)
                {
                    int newRow = rowNumber - deletedRowCount;
                    return $"{columnPart}{rowDollar}{newRow}";
                }

                // Reference is before the deleted block – unchanged.
                return match.Value;
            });
        }
    }
}