using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            // Define file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook;

            // Create a new workbook if the input file does not exist; otherwise load it
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook(); // creates a default workbook with one worksheet
            }

            // Example: modify some cells in the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue(10);          // set a value
            sheet.Cells["B1"].PutValue(20);          // set another value
            sheet.Cells["C1"].Formula = "=A1+B1";    // formula that depends on the modified cells

            // Recalculate all formulas in the workbook
            workbook.CalculateFormula();

            // Save the workbook
            workbook.Save(outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}