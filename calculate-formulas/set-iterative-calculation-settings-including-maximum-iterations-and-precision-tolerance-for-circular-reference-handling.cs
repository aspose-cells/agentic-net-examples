using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook (or load an existing one)
            Workbook workbook = new Workbook();

            // ------------------------------------------------------------
            // Set iterative calculation settings for circular reference handling
            // ------------------------------------------------------------
            // Use reflection to set properties that may not exist in older versions
            WorkbookSettings settings = workbook.Settings;
            Type settingsType = settings.GetType();

            PropertyInfo iterationProp = settingsType.GetProperty("Iteration");
            if (iterationProp != null && iterationProp.CanWrite)
                iterationProp.SetValue(settings, true);

            PropertyInfo maxIterProp = settingsType.GetProperty("MaxIteration");
            if (maxIterProp != null && maxIterProp.CanWrite)
                maxIterProp.SetValue(settings, 200);

            PropertyInfo precisionProp = settingsType.GetProperty("PrecisionAsDisplayed");
            if (precisionProp != null && precisionProp.CanWrite)
                precisionProp.SetValue(settings, true);

            // Optional: Force full calculation each time a calculation is triggered
            PropertyInfo forceFullCalcProp = settingsType.GetProperty("ForceFullCalculate");
            if (forceFullCalcProp != null && forceFullCalcProp.CanWrite)
                forceFullCalcProp.SetValue(settings, false);

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // ------------------------------------------------------------
            // Create a simple circular reference to demonstrate the settings
            // A1 = B1 + 1
            // B1 = A1 + 1
            // ------------------------------------------------------------
            cells["A1"].Formula = "B1+1";
            cells["B1"].Formula = "A1+1";

            // Perform calculation
            workbook.CalculateFormula();

            // Output the results after iterative calculation
            Console.WriteLine("After iterative calculation:");
            Console.WriteLine($"A1 = {cells["A1"].StringValue}");
            Console.WriteLine($"B1 = {cells["B1"].StringValue}");

            // Save the workbook to verify the settings are persisted
            string outputPath = "IterativeCalculationDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}