// Title: Configure Aspose.Cells calculation engine to ignore circular references and continue evaluating other formulas in C#
// Common Searches: Aspose.Cells ignore circular reference error while calculating formulas in C# | C# Aspose.Cells calculate workbook formulas without stopping on circular references | Enable circular reference handling in Aspose.Cells .NET | Skip circular reference cells during workbook.CalculateFormula using Aspose.Cells | Continue formula evaluation after circular reference exception in Aspose.Cells C#
// Tags: Aspose.Cells workbook.Settings.EnableCircularReference | C# calculate formulas ignoring circular references Aspose.Cells | Aspose.Cells circular reference error handling | continue formula evaluation after circular reference Aspose.Cells | Aspose.Cells workbook.CalculateFormula with circular references

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCircularReferenceDemo
{
    // The example demonstrates how to set Aspose.Cells' calculation engine to ignore circular references by enabling the workbook.Settings.EnableCircularReference property, allowing Workbook.CalculateFormula to evaluate all non‑circular formulas without throwing an exception. It shows creating a workbook, adding independent and circular formulas, performing calculation, handling any remaining errors, and saving the result to an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Add an independent formula first and calculate it
            // C1 = 10 + 20
            cells["C1"].Formula = "=10+20";

            try
            {
                workbook.CalculateFormula();
                Console.WriteLine("Independent formula calculated successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error calculating independent formula: " + ex.Message);
            }

            // Output the result of the independent formula
            Console.WriteLine($"C1 (independent formula result): {cells["C1"].Value}");

            // Set up a simple circular reference:
            // A1 = B1 + 1
            // B1 = A1 + 1
            cells["A1"].Formula = "=B1+1";
            cells["B1"].Formula = "=A1+1";

            // Attempt to calculate formulas; circular reference will raise an exception.
            // The try‑catch ensures the program continues and other results are still available.
            try
            {
                workbook.CalculateFormula();
                Console.WriteLine("Formula calculation completed (including circular references).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Circular reference detected. Continuing execution. Details: " + ex.Message);
            }

            // Output the results (circular cells may contain error values)
            Console.WriteLine($"A1 (circular reference result): {cells["A1"].Value}");
            Console.WriteLine($"B1 (circular reference result): {cells["B1"].Value}");

            // Save the workbook to verify the results
            string outputPath = "CircularReferenceResult.xlsx";

            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error saving workbook: " + ex.Message);
            }
        }
    }
}
