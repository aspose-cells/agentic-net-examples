using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Enable iterative calculation if the properties exist (compatible with different Aspose.Cells versions)
        var settings = workbook.Settings;
        var iterationProp = settings.GetType().GetProperty("Iteration");
        if (iterationProp != null && iterationProp.PropertyType == typeof(bool))
        {
            iterationProp.SetValue(settings, true);
        }

        var maxIterationProp = settings.GetType().GetProperty("MaxIteration");
        if (maxIterationProp != null && maxIterationProp.PropertyType == typeof(int))
        {
            maxIterationProp.SetValue(settings, 100);
        }

        // Get the first worksheet and its cells collection
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Set up a circular reference:
        // A1 = B1
        // B1 = A1
        cells["A1"].Formula = "=B1";
        cells["B1"].Formula = "=A1";

        // Add a third cell that references the circular pair to see propagation
        cells["C1"].Formula = "=A1+1";

        try
        {
            // Calculate all formulas
            workbook.CalculateFormula();

            // Output the results
            Console.WriteLine("After calculation with iteration enabled (max 100):");
            Console.WriteLine($"A1 = {cells["A1"].Value}");
            Console.WriteLine($"B1 = {cells["B1"].Value}");
            Console.WriteLine($"C1 = {cells["C1"].Value}");

            // Save the workbook to verify the results in Excel
            string outPath = "CircularReferenceIteration.xlsx";
            workbook.Save(outPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during calculation:");
            Console.WriteLine(ex.Message);
        }
    }
}