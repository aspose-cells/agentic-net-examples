using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the input workbook. Change this path to point to your actual file.
        const string inputFile = "input.xlsx";

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputFile);

            // Choose the worksheet to inspect. Here we use the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            int arrayFormulaCount = 0;

            // Iterate through all cells in the worksheet.
            foreach (Cell cell in cells)
            {
                // The IsArrayFormula property indicates whether the cell contains an array formula.
                if (cell.IsArrayFormula)
                {
                    arrayFormulaCount++;
                }
            }

            Console.WriteLine($"Worksheet \"{worksheet.Name}\" contains {arrayFormulaCount} array formula{(arrayFormulaCount == 1 ? "" : "s")}.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}