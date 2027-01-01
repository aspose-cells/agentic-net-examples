using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Load an existing workbook (replace with your actual file path)
        Workbook workbook = new Workbook("input.xlsx");

        // Calculate all formulas in the workbook using default calculation settings
        workbook.CalculateFormula();

        // Save the workbook after calculation (replace with your desired output path)
        workbook.Save("output.xlsx");
    }
}