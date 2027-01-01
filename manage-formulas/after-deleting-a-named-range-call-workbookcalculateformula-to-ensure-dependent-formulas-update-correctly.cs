// Title: Delete a named range and refresh dependent formulas using Workbook.CalculateFormula in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# remove a named range and update formulas | recalculate workbook after deleting a named range with Aspose.Cells | how to force formula recalculation after name removal in Aspose.Cells .NET | example of using Workbook.CalculateFormula after named range deletion | C# handling #NAME? error when a named range is deleted in Aspose.Cells
// Tags: named range deletion Aspose.Cells | Workbook.CalculateFormula method | formula recalculation after name removal | #NAME? error handling Aspose.Cells | C# Aspose.Cells workbook formula update

using System;
using System.IO;
using Aspose.Cells;

namespace NamedRangeDeletionDemo
{
    // The example creates a workbook, defines a named range, assigns a SUM formula that references it, calculates formulas, deletes the named range, calls Workbook.CalculateFormula again to refresh dependent cells (producing a #NAME? error), and saves the file, demonstrating proper formula updating after named range removal in Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate some sample data.
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);

                // -----------------------------------------------------------------
                // 3. Define a named range "MyRange" that refers to A1:A2.
                // -----------------------------------------------------------------
                // Add the name first, then set its reference.
                int nameIndex = workbook.Worksheets.Names.Add("MyRange");
                Name myRange = workbook.Worksheets.Names[nameIndex];
                myRange.RefersTo = "A1:A2";

                // -----------------------------------------------------------------
                // 4. Create a formula that depends on the named range.
                // -----------------------------------------------------------------
                // B1 will contain the sum of the values in MyRange.
                sheet.Cells["B1"].Formula = "=SUM(MyRange)";

                // -----------------------------------------------------------------
                // 5. Calculate formulas before deleting the named range.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                Console.WriteLine("Before deleting the named range:");
                Console.WriteLine($"B1 value (should be 30): {sheet.Cells["B1"].StringValue}");
                Console.WriteLine($"B1 formula: {sheet.Cells["B1"].Formula}");
                Console.WriteLine();

                // -----------------------------------------------------------------
                // 6. Delete the named range.
                // -----------------------------------------------------------------
                workbook.Worksheets.Names.Remove("MyRange");

                // -----------------------------------------------------------------
                // 7. Recalculate formulas after the named range has been removed.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                Console.WriteLine("After deleting the named range and recalculating:");
                Console.WriteLine($"B1 value (should be #NAME? error): {sheet.Cells["B1"].StringValue}");
                Console.WriteLine($"B1 formula (unchanged): {sheet.Cells["B1"].Formula}");
                Console.WriteLine();

                // -----------------------------------------------------------------
                // 8. Save the workbook to verify the result manually (optional).
                // -----------------------------------------------------------------
                string outputPath = "NamedRangeDeletionResult.xlsx";

                // Ensure the directory exists before saving.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
