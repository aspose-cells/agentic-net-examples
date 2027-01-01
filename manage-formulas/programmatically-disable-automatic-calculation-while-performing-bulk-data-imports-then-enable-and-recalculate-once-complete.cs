using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path to the workbook that will be created
        const string outputPath = "BulkImportResult.xlsx";

        // Path to a CSV file that simulates bulk data.
        // If the file does not exist we create a simple one with 10,000 rows.
        const string csvPath = "bulkdata.csv";
        EnsureCsvExists(csvPath, 10000);

        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // ------------------------------------------------------------
        // 1. Disable automatic calculation
        // ------------------------------------------------------------
        // Setting CalculationMode to Manual prevents recalculation after each cell change.
        workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;
        Console.WriteLine("Calculation mode set to: " + workbook.Settings.FormulaSettings.CalculationMode);

        // ------------------------------------------------------------
        // 2. Perform bulk import (read CSV line‑by‑line and write to cells)
        // ------------------------------------------------------------
        try
        {
            using (var reader = new StreamReader(csvPath))
            {
                int rowIndex = 0;
                while (!reader.EndOfStream)
                {
                    string line = reader.ReadLine();
                    if (string.IsNullOrEmpty(line))
                        continue;

                    // Split CSV line (comma as delimiter)
                    string[] values = line.Split(',');

                    for (int col = 0; col < values.Length; col++)
                    {
                        // Put the raw string value; Aspose.Cells will keep it as text.
                        cells[rowIndex, col].PutValue(values[col]);
                    }

                    rowIndex++;
                }
            }

            Console.WriteLine($"Imported {cells.MaxDataRow + 1} rows into the worksheet.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error during bulk import: " + ex.Message);
            // Restore automatic calculation before exiting
            workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;
            throw;
        }

        // ------------------------------------------------------------
        // 3. Re‑enable automatic calculation and force a full recalculation
        // ------------------------------------------------------------
        workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;
        Console.WriteLine("Calculation mode restored to: " + workbook.Settings.FormulaSettings.CalculationMode);

        // Force calculation of all formulas in the workbook
        workbook.CalculateFormula();
        Console.WriteLine("Workbook formulas have been recalculated.");

        // ------------------------------------------------------------
        // 4. Save the workbook
        // ------------------------------------------------------------
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error saving workbook: " + ex.Message);
        }
    }

    /// <summary>
    /// Creates a simple CSV file with the requested number of rows if it does not already exist.
    /// Each row contains three columns: Id, Name, and a simple value.
    /// </summary>
    private static void EnsureCsvExists(string path, int rows)
    {
        if (File.Exists(path))
            return;

        using (var writer = new StreamWriter(path))
        {
            // Header
            writer.WriteLine("Id,Name,Value");

            for (int i = 1; i <= rows; i++)
            {
                // Example data: Id, Name, Value
                writer.WriteLine($"{i},Item{i},{i * 10}");
            }
        }

        Console.WriteLine($"Created dummy CSV file with {rows} rows at '{Path.GetFullPath(path)}'.");
    }
}