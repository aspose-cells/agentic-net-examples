using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFilterDefinedNamesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the source workbook and the result workbook.
            // Adjust these paths as needed for your environment.
            string sourcePath = "input.xlsx";
            string resultPath = "filtered_output.xlsx";

            // Verify that the source file exists.
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Source file not found: {sourcePath}");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Load the workbook (Aspose.Cells does not expose a direct
                //    FilterDefinedNames property; loading the full workbook and
                //    using only required names is the supported approach).
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                Workbook workbook = new Workbook(sourcePath, loadOptions);
                Console.WriteLine("Workbook loaded.");

                // -----------------------------------------------------------------
                // 2. Demonstrate that the required named ranges are available.
                // -----------------------------------------------------------------
                // GetNamedRanges returns an array of Aspose.Cells.Range objects.
                Aspose.Cells.Range[] loadedRanges = workbook.Worksheets.GetNamedRanges();

                Console.WriteLine($"Number of named ranges loaded: {loadedRanges?.Length ?? 0}");
                if (loadedRanges != null)
                {
                    foreach (Aspose.Cells.Range rng in loadedRanges)
                    {
                        Console.WriteLine($"Name: {rng.Name}, Address: {rng.RefersTo}");
                    }
                }

                // -----------------------------------------------------------------
                // 3. Perform a calculation that depends on the loaded named ranges.
                // -----------------------------------------------------------------
                // For demonstration, assume there is a formula in cell C1 that uses
                // the named ranges "SalesData" and "TaxRate".
                Worksheet ws = workbook.Worksheets[0];
                ws.Cells["C1"].Formula = "=SUM(SalesData)*TaxRate";

                // Calculate all formulas in the workbook.
                workbook.CalculateFormula();
                Console.WriteLine($"Calculated value in C1: {ws.Cells["C1"].Value}");

                // -----------------------------------------------------------------
                // 4. Save the workbook to a new file.
                // -----------------------------------------------------------------
                workbook.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"Filtered workbook saved to: {resultPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}