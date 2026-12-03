// Title: Check if cell K10 has an in‑cell dropdown in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to determine if a specific cell has an in‑cell dropdown | C# read Excel data validation InCellDropDown property for cell K10 | detect dropdown list in Excel cell using Aspose.Cells .NET API | retrieve validation object for a cell and check InCellDropDown flag in Aspose.Cells | load workbook and verify data validation dropdown for cell K10 in C#
// Tags: Aspose.Cells validation dropdown detection | C# read InCellDropDown flag | Excel data validation check using Aspose.Cells | load workbook and get cell validation .NET | detect in‑cell dropdown in XLSX via Aspose.Cells

using System;
using Aspose.Cells;

namespace InCellDropdownCheck
{
    // The program loads a workbook, accesses the first worksheet, obtains the Validation object for cell K10, evaluates its InCellDropDown flag, and prints whether the cell uses an in‑cell dropdown.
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
                // Default file name – ensure this file exists in the working directory.
                workbookPath = "input.xlsx";
            }

            // Verify that the file exists before attempting to load it.
            if (!System.IO.File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Use the first worksheet (index 0). Adjust if a different sheet is required.
                Worksheet worksheet = workbook.Worksheets[0];

                // Access cell K10 (zero‑based indices: row 9, column 10).
                const int rowIndex = 9;      // Row 10 in Excel (0‑based)
                const int columnIndex = 10;  // Column K in Excel (0‑based)

                // Retrieve the validation object for the cell.
                Validation validation = worksheet.Cells[rowIndex, columnIndex].GetValidation();

                // Determine whether an in‑cell dropdown is enabled.
                bool hasDropdown = validation != null && validation.InCellDropDown;

                // Output the result.
                Console.WriteLine($"Cell K10 uses an in‑cell dropdown: {hasDropdown}");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.Error.WriteLine($"An exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
