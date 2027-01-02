using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsDictionaryExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the Excel file to process.
            // If a file path is supplied as the first argument, use it.
            // Otherwise, create a temporary workbook with sample data.
            string excelPath;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                excelPath = args[0];
                Console.WriteLine($"Loading workbook from: {excelPath}");
            }
            else
            {
                // Create a temporary workbook with sample data.
                excelPath = Path.Combine(Path.GetTempPath(), "SampleWorkbook.xlsx");
                CreateSampleWorkbook(excelPath);
                Console.WriteLine($"No valid input file supplied. Created sample workbook at: {excelPath}");
            }

            // Load the workbook.
            Workbook workbook;
            try
            {
                workbook = new Workbook(excelPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // We'll work with the first worksheet for simplicity.
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Dictionary to hold address -> value mapping.
            Dictionary<string, object> addressValueMap = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);

            // Enumerate all cells that have data (non‑null values).
            foreach (Cell cell in cells)
            {
                // Skip empty cells (Value is null).
                if (cell.Value == null)
                    continue;

                // Cell.Name returns the address in A1 notation (e.g., "B2").
                string address = cell.Name;

                // Store the raw value (could be string, double, DateTime, bool, etc.).
                addressValueMap[address] = cell.Value;
            }

            // Output the collected mappings.
            Console.WriteLine("\nCell Address -> Value Mapping:");
            foreach (var kvp in addressValueMap)
            {
                // Use ToString() safely; handle possible nulls (shouldn't happen because we filtered).
                string valueString = kvp.Value?.ToString() ?? "null";
                Console.WriteLine($"{kvp.Key} => {valueString}");
            }

            // Optionally, you could serialize the dictionary to JSON or another format here.
        }

        /// <summary>
        /// Creates a simple workbook with a few populated cells and saves it to the specified path.
        /// </summary>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells c = ws.Cells;

            c["A1"].PutValue("Product");
            c["B1"].PutValue("Price");
            c["A2"].PutValue("Apple");
            c["B2"].PutValue(1.25);
            c["A3"].PutValue("Banana");
            c["B3"].PutValue(0.75);
            c["A4"].PutValue("Total");
            c["B4"].Formula = "=SUM(B2:B3)";

            // Calculate the formula so that B4 has a concrete value.
            wb.CalculateFormula();

            // Ensure the directory exists.
            string directory = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                Directory.CreateDirectory(directory);

            wb.Save(path, SaveFormat.Xlsx);
        }
    }
}