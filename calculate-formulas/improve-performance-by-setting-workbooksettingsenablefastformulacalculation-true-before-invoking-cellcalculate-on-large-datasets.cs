using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the input workbook containing a large number of formulas.
        string inputPath = "LargeDataset.xlsx";

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        // Load the workbook.
        Workbook workbook = null;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // PERFORMANCE IMPROVEMENT
        // Enable the fast formula calculation engine before any calculation.
        // Note: EnableFastFormulaCalculation property may not be available in older versions.
        // ------------------------------------------------------------
        // workbook.Settings.EnableFastFormulaCalculation = true; // Uncomment if supported.

        // Optional: configure calculation options (e.g., disable iterative calc if not needed)
        CalculationOptions calcOptions = new CalculationOptions
        {
            // Keep defaults unless you have specific needs.
        };

        // Iterate through all worksheets and calculate each cell that contains a formula.
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            Cells cells = sheet.Cells;

            // Using the Cells iterator to visit every cell efficiently.
            foreach (Cell cell in cells)
            {
                // Skip cells without formulas.
                if (string.IsNullOrEmpty(cell.Formula))
                    continue;

                try
                {
                    // Calculate the cell using the specified calculation options.
                    cell.Calculate(calcOptions);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to calculate cell {cell.Name} in sheet \"{sheet.Name}\": {ex.Message}");
                }
            }
        }

        // Save the workbook with calculated values.
        string outputPath = "LargeDataset_Calculated.xlsx";
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
        finally
        {
            // Ensure resources are released.
            workbook?.Dispose();
        }
    }
}