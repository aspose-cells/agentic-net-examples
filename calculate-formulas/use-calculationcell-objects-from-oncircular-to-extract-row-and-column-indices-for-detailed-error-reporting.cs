using System;
using System.IO;
using Aspose.Cells;

class CircularReferenceDemo
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add formulas that create a circular reference
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].Formula = "=B1";
            sheet.Cells["B1"].Formula = "=A1";

            // Attempt to calculate formulas; Aspose.Cells will detect the circular reference
            try
            {
                workbook.CalculateFormula();
                Console.WriteLine("Calculation completed without detecting a circular reference.");
            }
            catch (Exception ex)
            {
                // Aspose.Cells throws an exception when a circular reference is found
                Console.WriteLine($"Circular reference detected: {ex.Message}");
            }

            // Save the workbook
            string outputFile = "CircularReferenceDemo.xlsx";
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved to: {Path.GetFullPath(outputFile)}");
        }
        catch (Exception e)
        {
            // Catch any unexpected errors
            Console.WriteLine($"Unexpected error: {e.Message}");
        }
    }
}