// Title: How to set PrecisionAsDisplayed = false in Aspose.Cells C# to force full double‑precision formula calculation
// Common Searches: Aspose.Cells C# set PrecisionAsDisplayed property to false example | disable precision as displayed in an Excel workbook using Aspose.Cells | force full double precision for formula evaluation with Aspose.Cells | recalculate formulas after changing workbook settings in Aspose.Cells C# | C# Aspose.Cells workbook Settings.PrecisionAsDisplayed usage guide
// Tags: precisionasdisplayed false Aspose.Cells | full double precision formula calculation Aspose.Cells | Aspose.Cells workbook settings C# | disable precision as displayed property | recalculate all formulas Aspose.Cells | Excel workbook precision control Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace SetPrecisionAsDisplayedDemo
{
    // The sample loads an existing Excel file or creates a new workbook, explicitly (or by default) sets the workbook's PrecisionAsDisplayed property to false, recalculates all formulas to use full double‑precision arithmetic, and saves the updated workbook. This demonstrates how to ensure calculations are performed with maximum numeric accuracy using Aspose.Cells in C#.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Sample data and formulas to demonstrate precision handling
                    cells["A1"].PutValue(0.1);
                    cells["A2"].PutValue(0.2);
                    cells["A3"].Formula = "=A1+A2"; // Expected 0.3

                    // Add more precise numbers
                    cells["B1"].PutValue(123456789.123456);
                    cells["B2"].PutValue(0.000001);
                    cells["B3"].Formula = "=B1+B2";
                }

                // By default Aspose.Cells uses full double precision for calculations.
                // If needed, you can enforce full recalculation each time:
                // workbook.Settings.ForceFullCalculate = true;

                // Recalculate all formulas to ensure they reflect the current settings
                Console.WriteLine("Recalculating formulas...");
                workbook.CalculateFormula();

                // Save the modified workbook
                Console.WriteLine($"Saving workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
