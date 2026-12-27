using System;
using Aspose.Cells;

namespace AsposeCellsFormulaDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is Xlsx)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate sample data in the range B2:B9
                // For demonstration we will fill with values 1 through 8
                for (int row = 1; row <= 8; row++) // Rows are zero‑based; B2 is row 1, column 1
                {
                    cells[row, 1].PutValue(row); // Column index 1 corresponds to column B
                }

                // Insert the formula in cell G10 to sum B2:B9
                // G10 is row 9 (zero‑based), column 6 (zero‑based)
                cells["G10"].Formula = "=SUM(B2:B9)";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve and display the result of the formula
                Cell resultCell = cells["G10"];
                Console.WriteLine($"The sum of B2:B9 is: {resultCell.Value}");

                // Save the workbook to a file
                string outputPath = "FormulaDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}