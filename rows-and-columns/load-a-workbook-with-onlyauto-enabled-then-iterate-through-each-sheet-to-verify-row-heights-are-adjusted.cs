using System;
using System.IO;
using Aspose.Cells;

namespace OnlyAutoRowHeightCheck
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file to be loaded.
            // Adjust the path as necessary for your environment.
            string inputFile = "sample.xlsx";

            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: The file \"{inputFile}\" does not exist.");
                return;
            }

            Workbook workbook = null;
            try
            {
                // Load the workbook from the file.
                workbook = new Workbook(inputFile);
                Console.WriteLine($"Workbook \"{inputFile}\" loaded successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            Console.WriteLine("\n--- Row Height Verification (OnlyAuto simulation) ---");

            // Iterate through each worksheet.
            for (int sheetIdx = 0; sheetIdx < workbook.Worksheets.Count; sheetIdx++)
            {
                Worksheet worksheet = workbook.Worksheets[sheetIdx];
                Console.WriteLine($"\nWorksheet {sheetIdx}: \"{worksheet.Name}\"");

                // Iterate through each row in the worksheet.
                // Row height of 0 indicates the default height (not custom set).
                for (int rowIdx = 0; rowIdx < worksheet.Cells.MaxDataRow + 1; rowIdx++)
                {
                    Row row = worksheet.Cells.Rows[rowIdx];
                    double originalHeight = row.Height; // Height in points (0 = default)

                    // Simulate OnlyAuto: auto‑fit only rows that have not been custom‑heighted.
                    if (originalHeight == 0)
                    {
                        try
                        {
                            worksheet.AutoFitRow(rowIdx);
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"  Row {rowIdx,4}: AutoFit failed – {ex.Message}");
                            continue;
                        }
                    }

                    double finalHeight = row.Height; // Height after possible auto‑fit
                    Console.WriteLine($"  Row {rowIdx,4}: Height = {finalHeight:F2} pt");
                }
            }

            Console.WriteLine("\nVerification completed.");
        }
    }
}