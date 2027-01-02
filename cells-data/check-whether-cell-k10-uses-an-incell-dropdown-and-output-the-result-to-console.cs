using System;
using Aspose.Cells;

namespace InCellDropdownChecker
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                Console.Write("Enter the full path to the Excel file: ");
                workbookPath = Console.ReadLine()?.Trim();
            }

            if (string.IsNullOrEmpty(workbookPath))
            {
                Console.WriteLine("No workbook path provided. Exiting.");
                return;
            }

            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"File not found: {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Use the first worksheet (index 0). Adjust if needed.
                Worksheet worksheet = workbook.Worksheets[0];

                // Access cell K10 (zero‑based indices: row 9, column 10).
                const int targetRow = 9;      // Row 10 in Excel (0‑based)
                const int targetColumn = 10; // Column K in Excel (0‑based)

                // Retrieve the validation object for the cell.
                Validation validation = worksheet.Cells[targetRow, targetColumn].GetValidation();

                bool hasInCellDropdown = false;

                if (validation != null)
                {
                    // The InCellDropDown property indicates whether a dropdown is shown.
                    hasInCellDropdown = validation.InCellDropDown;
                }
                else
                {
                    // No validation attached to the cell means no dropdown.
                    hasInCellDropdown = false;
                }

                Console.WriteLine($"Cell K10 {(hasInCellDropdown ? "uses" : "does NOT use")} an in‑cell dropdown.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}