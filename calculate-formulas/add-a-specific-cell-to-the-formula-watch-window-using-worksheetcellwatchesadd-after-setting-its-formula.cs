using System;
using Aspose.Cells;

namespace FormulaWatchDemo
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
                worksheet.Name = "DemoSheet";

                // Populate some sample data
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["B1"].PutValue(5);
                worksheet.Cells["B2"].PutValue(15);

                // Set a formula in cell C3 that sums the range A1:B2
                const string targetCellName = "C3";
                worksheet.Cells[targetCellName].Formula = "=SUM(A1:B2)";

                // Calculate formulas so the result is stored
                workbook.CalculateFormula();

                // Add the cell to the Formula Watch Window
                // CellWatches.Add returns the index of the newly added watch
                int watchIndex = worksheet.CellWatches.Add(targetCellName);

                // Retrieve the watch object for verification
                CellWatch watch = worksheet.CellWatches[watchIndex];

                // Output watch information to the console
                Console.WriteLine("Cell Watch Added:");
                Console.WriteLine($"  Index       : {watchIndex}");
                Console.WriteLine($"  Cell Name   : {watch.CellName}");
                Console.WriteLine($"  Row         : {watch.Row}");
                Console.WriteLine($"  Column      : {watch.Column}");
                Console.WriteLine($"  Current Value: {worksheet.Cells[watch.Row, watch.Column].StringValue}");
                Console.WriteLine($"  Formula     : {worksheet.Cells[watch.Row, watch.Column].Formula}");

                // Save the workbook to a file
                const string outputPath = "FormulaWatchDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}