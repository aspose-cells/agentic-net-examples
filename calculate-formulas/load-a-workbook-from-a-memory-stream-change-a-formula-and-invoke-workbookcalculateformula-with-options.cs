// Title: Loading an Excel workbook from a MemoryStream, updating a cell formula, and performing a full recalculation with CalculationOptions in Aspose.Cells for .NET (C#)
// Common Searches: asp.net load excel from memory stream using Aspose.Cells C# | programmatically change a cell formula with Aspose.Cells | recalculate worksheet formulas with custom options Aspose.Cells C# | use CalculationOptions recursive true in Aspose.Cells | force full worksheet recalculation Aspose.Cells C#
// Tags: memory stream workbook loading Aspose.Cells | update cell formula Aspose.Cells C# | Worksheet.CalculateFormula with CalculationOptions | recursive formula evaluation Aspose.Cells | force full recalculation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook in memory, saves it to a MemoryStream, reloads it, replaces the SUM formula in cell B1 with AVERAGE, configures CalculationOptions (Recursive=true, IgnoreError=false), and calls Worksheet.CalculateFormula with those options and a full‑recalculation flag, then outputs the updated value.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a sample workbook in memory.
            // ------------------------------------------------------------
            Workbook sourceWorkbook = new Workbook();
            Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
            sourceSheet.Name = "Sample";

            // Populate some numeric data.
            sourceSheet.Cells["A1"].PutValue(10);
            sourceSheet.Cells["A2"].PutValue(20);
            sourceSheet.Cells["A3"].PutValue(30);

            // Initial formula – sum of the three numbers.
            sourceSheet.Cells["B1"].Formula = "=SUM(A1:A3)";

            // ------------------------------------------------------------
            // 2. Save the workbook to a MemoryStream.
            // ------------------------------------------------------------
            using (MemoryStream memory = new MemoryStream())
            {
                sourceWorkbook.Save(memory, SaveFormat.Xlsx);
                memory.Position = 0; // rewind for reading

                // ------------------------------------------------------------
                // 3. Load a new workbook from the MemoryStream.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(memory);

                // ------------------------------------------------------------
                // 4. Change the formula in cell B1.
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Cells["B1"].Formula = "=AVERAGE(A1:A3)";

                // ------------------------------------------------------------
                // 5. Prepare calculation options.
                // ------------------------------------------------------------
                CalculationOptions options = new CalculationOptions
                {
                    // Calculate dependent cells in other worksheets as well.
                    Recursive = true,

                    // Do not ignore errors – we want to see any problems.
                    IgnoreError = false
                };

                // ------------------------------------------------------------
                // 6. Invoke Worksheet.CalculateFormula with the options.
                // ------------------------------------------------------------
                // The second argument (true) forces a full recalculation.
                sheet.CalculateFormula(options, true);

                // ------------------------------------------------------------
                // 7. Output the result.
                // ------------------------------------------------------------
                Console.WriteLine("After recalculation, B1 = " + sheet.Cells["B1"].StringValue);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
