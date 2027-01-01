using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a workbook in memory and add some sample data.
            // ------------------------------------------------------------
            Workbook originalWorkbook = new Workbook();
            Worksheet originalSheet = originalWorkbook.Worksheets[0];
            originalSheet.Name = "Data";

            // Populate cells with numeric values.
            originalSheet.Cells["A1"].PutValue(10);
            originalSheet.Cells["A2"].PutValue(20);
            originalSheet.Cells["A3"].PutValue(30);

            // Set an initial formula (SUM) in B1.
            originalSheet.Cells["B1"].Formula = "=SUM(A1:A3)";

            // ------------------------------------------------------------
            // 2. Save the workbook to a MemoryStream.
            // ------------------------------------------------------------
            using (MemoryStream memoryStream = new MemoryStream())
            {
                originalWorkbook.Save(memoryStream, SaveFormat.Xlsx);
                memoryStream.Position = 0; // Reset stream position for reading.

                // ------------------------------------------------------------
                // 3. Load a new workbook from the MemoryStream.
                // ------------------------------------------------------------
                Workbook loadedWorkbook = new Workbook(memoryStream);
                Worksheet loadedSheet = loadedWorkbook.Worksheets[0];

                // ------------------------------------------------------------
                // 4. Change the formula in B1 to AVERAGE.
                // ------------------------------------------------------------
                loadedSheet.Cells["B1"].Formula = "=AVERAGE(A1:A3)";

                // ------------------------------------------------------------
                // 5. Prepare calculation options.
                // ------------------------------------------------------------
                CalculationOptions calcOptions = new CalculationOptions
                {
                    Recursive = true,      // Recalculate dependent worksheets if any.
                    IgnoreError = false    // Do not ignore errors during calculation.
                };

                // ------------------------------------------------------------
                // 6. Calculate all formulas using the options.
                // ------------------------------------------------------------
                // Workbook.CalculateFormula has an overload that accepts CalculationOptions.
                loadedWorkbook.CalculateFormula(calcOptions);

                // ------------------------------------------------------------
                // 7. Output the calculated result.
                // ------------------------------------------------------------
                Console.WriteLine("Calculated value in B1: " + loadedSheet.Cells["B1"].StringValue);

                // ------------------------------------------------------------
                // 8. Save the resulting workbook to a file (optional verification).
                // ------------------------------------------------------------
                string resultPath = "Result.xlsx";
                loadedWorkbook.Save(resultPath, SaveFormat.Xlsx);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}