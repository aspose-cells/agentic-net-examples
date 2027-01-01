// Title: Retrieve data validation type and formulas of cell J5 using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# read data validation type from a specific cell | Get Formula1 and Formula2 of cell J5 with Aspose.Cells | Check if an Excel cell has validation and output its type in C# | Programmatically extract validation details of a cell using Aspose.Cells .NET | Load workbook and read validation settings of cell J5 in C#
// Tags: Aspose.Cells read cell validation | worksheet.Validations.GetValidationInCell example | C# extract validation type Excel | Aspose.Cells retrieve Formula1 Formula2 | Excel data validation inspection Aspose.Cells

using System;
using Aspose.Cells;

namespace ValidationInfoRetriever
{
    // The sample loads an Excel workbook, accesses the first worksheet, uses worksheet.Validations.GetValidationInCell to obtain any data validation applied to cell J5, and logs the validation type along with Formula1 and Formula2 values, handling cases where no validation exists or an error occurs.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that contains the target cell.
            // Adjust the path as needed; the file must exist.
            const string workbookPath = "input.xlsx";

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Access the first worksheet (index 0). Change if needed.
                Worksheet worksheet = workbook.Worksheets[0];

                // Cell J5 corresponds to row index 4 (zero‑based) and column index 9.
                const int targetRow = 4;   // J5 row
                const int targetColumn = 9; // J5 column

                // Retrieve the validation applied to the cell, if any.
                Validation validation = worksheet.Validations.GetValidationInCell(targetRow, targetColumn);

                if (validation == null)
                {
                    Console.WriteLine("Cell J5 does not have any data validation applied.");
                }
                else
                {
                    // Log validation type.
                    Console.WriteLine($"Cell J5 Validation Type: {validation.Type}");

                    // Log Formula1 and Formula2 (if they are set).
                    // Formula1 and Formula2 may be null or empty strings.
                    string formula1 = validation.Formula1 ?? string.Empty;
                    string formula2 = validation.Formula2 ?? string.Empty;

                    Console.WriteLine($"Formula1: {(string.IsNullOrWhiteSpace(formula1) ? "(none)" : formula1)}");
                    Console.WriteLine($"Formula2: {(string.IsNullOrWhiteSpace(formula2) ? "(none)" : formula2)}");
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
