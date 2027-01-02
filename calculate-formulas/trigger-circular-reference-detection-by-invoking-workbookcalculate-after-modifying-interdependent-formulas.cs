using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Set up interdependent formulas that create a circular reference
        // A1 depends on B1 and B1 depends on A1
        cells["A1"].Formula = "=B1";
        cells["B1"].Formula = "=A1";

        // Iteration is disabled by default; no explicit setting required for this version

        try
        {
            // Trigger calculation of all formulas in the workbook
            workbook.CalculateFormula();

            Console.WriteLine("Workbook.CalculateFormula() completed without throwing an exception.");
        }
        catch (Exception ex)
        {
            // Aspose.Cells throws an exception when a circular reference is detected
            Console.WriteLine("Exception caught during calculation: " + ex.Message);
        }

        // After calculation, cells involved in the circular reference contain an error value
        Console.WriteLine($"A1 Value: {cells["A1"].StringValue}");
        Console.WriteLine($"B1 Value: {cells["B1"].StringValue}");

        // Save the workbook to inspect the result in Excel (optional)
        string outputPath = "CircularReferenceDemo.xlsx";
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}