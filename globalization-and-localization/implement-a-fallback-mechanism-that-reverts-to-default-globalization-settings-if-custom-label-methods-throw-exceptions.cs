// Title: How to fallback to default GlobalizationSettings in Aspose.Cells when custom label methods throw exceptions (C# .NET)
// Common Searches: Aspose.Cells C# revert to default globalization settings after GetBooleanValueString throws exception | Implement try‑catch fallback for custom GlobalizationSettings in an Aspose.Cells workbook | Handle errors from custom GlobalizationSettings methods in Aspose.Cells .NET | Example of switching to default GlobalizationSettings when custom localization fails in Aspose.Cells | Aspose.Cells fallback mechanism for globalization exceptions in C#
// Tags: Aspose.Cells fallback globalization settings | C# custom GlobalizationSettings exception handling | Aspose.Cells workbook default localization recovery | Aspose.Cells GetBooleanValueString error handling | Aspose.Cells GetErrorValueString fallback

using System;
using Aspose.Cells;

namespace AsposeCellsGlobalizationFallback
{
    // Custom globalization settings that deliberately throw exceptions for demonstration.
    // The example creates a Workbook, assigns a FaultyGlobalizationSettings class that deliberately throws InvalidOperationException for true boolean values and the "#DIV/0!" error, and reads cell string values inside a try‑catch loop. On the first exception the code switches the workbook's Settings.GlobalizationSettings back to a new default GlobalizationSettings instance, retries the failed cell, and then reads all cells without further checks before saving the workbook.
    public class FaultyGlobalizationSettings : GlobalizationSettings
    {
        // Throw an exception when the boolean value is true.
        public override string GetBooleanValueString(bool bv)
        {
            if (bv)
                throw new InvalidOperationException("Simulated failure in GetBooleanValueString for true value.");
            // For false, use the base implementation.
            return base.GetBooleanValueString(bv);
        }

        // Throw an exception for a specific error string.
        public override string GetErrorValueString(string err)
        {
            if (err == "#DIV/0!")
                throw new InvalidOperationException("Simulated failure in GetErrorValueString for #DIV/0!.");
            // For other errors, use the base implementation.
            return base.GetErrorValueString(err);
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and obtain the first worksheet's cells collection.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate cells with values that will trigger the custom globalization methods.
            cells[0, 0].PutValue(true);               // Boolean true – will cause exception in GetBooleanValueString.
            cells[0, 1].PutValue(false);              // Boolean false – should be fine.
            cells[0, 2].PutValue("#DIV/0!");          // Error that will cause exception in GetErrorValueString.
            cells[0, 3].PutValue("#NAME?");           // Another error – should be fine.
            cells[0, 4].PutValue(12345);              // Numeric value – unaffected by globalization settings.

            // Apply the faulty custom globalization settings.
            workbook.Settings.GlobalizationSettings = new FaultyGlobalizationSettings();

            Console.WriteLine("=== Attempting to read cell values with faulty custom globalization settings ===");
            bool fallbackOccurred = false;

            // Try to read each cell's string representation.
            for (int col = 0; col <= 4; col++)
            {
                try
                {
                    string value = cells[0, col].StringValue;
                    Console.WriteLine($"Cell[0,{col}] = \"{value}\"");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Exception while processing Cell[0,{col}]: {ex.Message}");
                    // On first failure, revert to default globalization settings.
                    if (!fallbackOccurred)
                    {
                        Console.WriteLine("Reverting to default globalization settings...");
                        workbook.Settings.GlobalizationSettings = new GlobalizationSettings(); // default
                        fallbackOccurred = true;
                    }

                    // After fallback, retry the current cell.
                    try
                    {
                        string fallbackValue = cells[0, col].StringValue;
                        Console.WriteLine($"[After fallback] Cell[0,{col}] = \"{fallbackValue}\"");
                    }
                    catch (Exception fallbackEx)
                    {
                        // If even the default settings fail (unlikely), report it.
                        Console.WriteLine($"[After fallback] Still failed for Cell[0,{col}]: {fallbackEx.Message}");
                    }
                }
            }

            // Demonstrate that subsequent cells are now using the default settings without further checks.
            Console.WriteLine("\n=== Reading all cells again after fallback (should be error‑free) ===");
            for (int col = 0; col <= 4; col++)
            {
                string value = cells[0, col].StringValue;
                Console.WriteLine($"Cell[0,{col}] = \"{value}\"");
            }

            // Optionally save the workbook to verify the visual representation.
            string outputPath = "GlobalizationFallbackDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");
        }
    }
}
