using System;
using Aspose.Cells;

namespace DeleteOptionsUpdateReferenceDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output file
            const string outputPath = "DeleteOptionsDemo.xlsx";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some data
            // Row 0 (A1, B1) will be deleted later
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["B1"].PutValue(20);
            // Row 1 (A2, B2) will stay
            sheet.Cells["A2"].PutValue(5);
            sheet.Cells["B2"].PutValue(15);

            // Add a formula that references the cells we will delete
            // C2 will calculate =A1+B1 (which will be moved after deletion)
            sheet.Cells["C2"].Formula = "=A1+B1";

            // Display the formula result before deletion
            workbook.CalculateFormula();
            Console.WriteLine("Before deletion:");
            Console.WriteLine($"C2 (Formula: {sheet.Cells["C2"].Formula}) = {sheet.Cells["C2"].Value}");

            // Set DeleteOptions.UpdateReference to true so that formulas are updated
            DeleteOptions deleteOptions = new DeleteOptions
            {
                UpdateReference = true
            };

            // Delete the first row (row index 0) using the options
            // The method signature: DeleteRows(int rowIndex, int totalRows, DeleteOptions options)
            sheet.Cells.DeleteRows(0, 1, deleteOptions);

            // Recalculate formulas after the row deletion
            workbook.CalculateFormula();

            // Display the updated formula result
            Console.WriteLine("\nAfter deletion (UpdateReference = true):");
            Console.WriteLine($"C2 (now at row 1) = {sheet.Cells["C2"].Value}");
            Console.WriteLine($"Formula after update: {sheet.Cells["C2"].Formula}");

            // Save the workbook to verify the changes
            workbook.Save(outputPath);
            Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
        }
    }
}