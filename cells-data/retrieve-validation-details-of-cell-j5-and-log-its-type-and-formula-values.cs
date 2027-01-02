using System;
using Aspose.Cells;

namespace ValidationInfoRetriever
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path.
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Access the first worksheet (you can change the index or name as needed).
                Worksheet worksheet = workbook.Worksheets[0];

                // Cell J5 corresponds to row index 4 (zero‑based) and column index 9.
                const int targetRow = 4;   // Row 5
                const int targetColumn = 9; // Column J

                // Retrieve the validation applied to the cell, if any.
                Validation validation = worksheet.Validations.GetValidationInCell(targetRow, targetColumn);

                if (validation != null)
                {
                    Console.WriteLine("Validation details for cell J5:");
                    Console.WriteLine($"- Type          : {validation.Type}");
                    Console.WriteLine($"- Formula1      : {validation.Formula1}");
                    Console.WriteLine($"- Formula2      : {validation.Formula2}");
                    Console.WriteLine($"- InCellDropDown: {validation.InCellDropDown}");
                }
                else
                {
                    Console.WriteLine("No validation is applied to cell J5.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}