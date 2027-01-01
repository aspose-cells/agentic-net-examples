using System;
using Aspose.Cells;

namespace AddSumFormulaExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate column E (index 4) with sample numeric data from row 2 to row 100
                // Row and column indexes are zero‑based
                for (int row = 1; row <= 99; row++) // rows 2‑100 => indexes 1‑99
                {
                    // Example: value = row number * 10
                    worksheet.Cells[row, 4].PutValue((row + 1) * 10);
                }

                // Define the cell where the sum formula will be placed (e.g., E101)
                int formulaRowIndex = 100; // row 101 (zero‑based)
                int formulaColumnIndex = 4; // column E (zero‑based)

                // Set the SUM formula for E2:E100
                // Formula string must use A1 style notation
                string sumFormula = "SUM(E2:E100)";
                worksheet.Cells[formulaRowIndex, formulaColumnIndex].Formula = sumFormula;

                // Calculate the formula so the result is stored in the cell
                workbook.CalculateFormula();

                // Save the workbook to a file
                string outputPath = "SumFormulaResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Formula in cell E101: {worksheet.Cells[formulaRowIndex, formulaColumnIndex].Formula}");
                Console.WriteLine($"Calculated result in cell E101: {worksheet.Cells[formulaRowIndex, formulaColumnIndex].Value}");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred while adding the sum formula:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}