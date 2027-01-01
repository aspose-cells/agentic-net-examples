using System;
using Aspose.Cells;

namespace WatchWindowDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "WatchDemo.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DemoSheet";

            // Populate some cells with data
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["B1"].PutValue(20);

            // Add a formula that depends on A1 and B1
            sheet.Cells["C1"].Formula = "=A1+B1";

            // Add a watch for the formula cell (C1)
            int watchIndex = sheet.CellWatches.Add("C1");
            Console.WriteLine($"Watch added for cell C1 at index {watchIndex}.");

            // Display watch information before evaluation
            CellWatch watchBefore = sheet.CellWatches[watchIndex];
            Console.WriteLine($"Before evaluation - Cell: {watchBefore.CellName}, Row: {watchBefore.Row}, Column: {watchBefore.Column}");

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Retrieve the evaluated value
            Cell evaluatedCell = sheet.Cells["C1"];
            Console.WriteLine($"Evaluated value of C1: {evaluatedCell.Value}");

            // After evaluation, remove the watch
            // Verify that the index is still valid (it should be, unless the collection changed)
            if (watchIndex >= 0 && watchIndex < sheet.CellWatches.Count)
            {
                sheet.CellWatches.RemoveAt(watchIndex);
                Console.WriteLine($"Watch at index {watchIndex} removed.");
            }
            else
            {
                Console.WriteLine("Watch index is out of range; cannot remove.");
            }

            // Confirm that the watch collection is now empty
            Console.WriteLine($"Current watch count: {sheet.CellWatches.Count}");

            // Save the workbook to disk
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");

            // Clean up
            workbook.Dispose();
        }
    }
}