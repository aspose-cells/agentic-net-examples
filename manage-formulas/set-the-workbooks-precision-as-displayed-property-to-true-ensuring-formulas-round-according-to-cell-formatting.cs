// Title: Set Precision As Displayed in Aspose.Cells (C#) to Round Formula Results According to Cell Formatting
// Common Searches: Aspose.Cells C# set workbook precision as displayed property | round formula results to cell number format using Aspose.Cells | enable displayed precision for calculations in Aspose.Cells .NET | use reflection to set PrecisionAsDisplayed in older Aspose.Cells versions | calculate formulas after changing PrecisionAsDisplayed in C#
// Tags: workbook Settings.PrecisionAsDisplayed C# | rounding formulas to displayed format Aspose.Cells | apply two-decimal number style Aspose.Cells | force formula calculation after precision change | reflection property setting Aspose.Cells compatibility

using System;
using System.IO;
using Aspose.Cells;

// The example loads or creates an Excel workbook, uses reflection to enable the Settings.PrecisionAsDisplayed flag, applies a two‑decimal number style to a cell, inserts a formula that adds a small increment, forces formula recalculation, displays both raw and formatted results, and saves the workbook.
class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output Excel files.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Verify that the input file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: '{inputPath}'. A new workbook will be created.");
        }

        Workbook workbook;
        try
        {
            workbook = File.Exists(inputPath) ? new Workbook(inputPath) : new Workbook();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook from '{inputPath}': {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // Set the workbook's precision as displayed property to true.
        // Use reflection to maintain compatibility with versions that may
        // not expose the property directly.
        // ------------------------------------------------------------
        try
        {
            var precisionProp = workbook.Settings.GetType().GetProperty("PrecisionAsDisplayed");
            if (precisionProp != null && precisionProp.CanWrite)
            {
                precisionProp.SetValue(workbook.Settings, true);
                Console.WriteLine("PrecisionAsDisplayed set to true.");
            }
            else
            {
                Console.WriteLine("PrecisionAsDisplayed property not available in this Aspose.Cells version.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error setting PrecisionAsDisplayed: {ex.Message}");
        }

        // ------------------------------------------------------------
        // Demonstrate the effect of PrecisionAsDisplayed.
        // 1. Put a raw value with many decimal places into B1.
        // 2. Apply a number format that shows only two decimal places.
        // 3. In C1 place a formula that adds a small amount (0.005) to B1.
        // ------------------------------------------------------------
        Worksheet sheet = workbook.Worksheets[0];

        // Create a style that displays numbers with two decimal places.
        Style twoDecimalStyle = workbook.CreateStyle();
        twoDecimalStyle.Number = 2; // Built‑in format "0.00"

        // Cell B1: raw value with many decimals, then apply the style.
        Cell cellB1 = sheet.Cells["B1"];
        cellB1.PutValue(10.12345);
        cellB1.SetStyle(twoDecimalStyle);

        // Cell C1: formula that adds 0.005 to B1.
        Cell cellC1 = sheet.Cells["C1"];
        cellC1.Formula = "=B1+0.005";

        // Force calculation of all formulas.
        try
        {
            workbook.CalculateFormula();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during formula calculation: {ex.Message}");
        }

        // Output the results to the console.
        Console.WriteLine($"B1 displayed value (2 decimals): {cellB1.StringValue}");
        Console.WriteLine($"C1 raw calculated value: {cellC1.Value}");
        Console.WriteLine($"C1 displayed value (2 decimals): {cellC1.StringValue}");

        // Save the modified workbook.
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook to '{outputPath}': {ex.Message}");
        }
    }
}
