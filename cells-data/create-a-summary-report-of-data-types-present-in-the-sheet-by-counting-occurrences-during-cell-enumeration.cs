using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CellDataTypeSummary
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output_with_summary.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook or create a sample one if the file is missing
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    Console.WriteLine($"File \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Get the first worksheet for analysis
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Dictionary to hold counts for each CellValueType
                Dictionary<CellValueType, int> typeCounts = new Dictionary<CellValueType, int>();

                // Determine the used range
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                // Enumerate each cell in the used range
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];

                        // Skip completely empty cells (no value and no formula)
                        if (cell.Type == CellValueType.IsNull)
                            continue;

                        CellValueType valueType = cell.Type;

                        if (typeCounts.ContainsKey(valueType))
                            typeCounts[valueType]++;
                        else
                            typeCounts[valueType] = 1;
                    }
                }

                // Output the summary to the console
                Console.WriteLine("\n--- Data Type Summary ---");
                foreach (var kvp in typeCounts)
                {
                    Console.WriteLine($"{kvp.Key}: {kvp.Value}");
                }

                // Write the summary into a new worksheet called "Summary"
                try
                {
                    WriteSummaryWorksheet(workbook, typeCounts);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error while writing summary worksheet: {ex.Message}");
                }

                // Save the workbook with the new summary sheet
                workbook.Save(outputPath);
                Console.WriteLine($"\nSummary worksheet added and workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook with mixed data types for demonstration purposes.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells c = ws.Cells;

            // Text
            c["A1"].PutValue("Hello");
            // Number
            c["A2"].PutValue(12345);
            // DateTime
            c["A3"].PutValue(DateTime.Now);
            // Boolean
            c["A4"].PutValue(true);
            // Formula (numeric result)
            c["A5"].Formula = "=SUM(A2,10)";
            // Formula (text result)
            c["A6"].Formula = "=CONCAT(\"Aspose\",\" \",\"Cells\")";
            // Error (division by zero)
            c["A7"].Formula = "=1/0";

            // Some blank cells are left intentionally

            return wb;
        }

        /// <summary>
        /// Adds a new worksheet named "Summary" and writes the data type counts into it.
        /// </summary>
        private static void WriteSummaryWorksheet(Workbook workbook, Dictionary<CellValueType, int> counts)
        {
            // Remove existing Summary sheet if present
            Worksheet existingSheet = workbook.Worksheets["Summary"];
            if (existingSheet != null)
            {
                int existingIndex = workbook.Worksheets.IndexOf(existingSheet);
                if (existingIndex != -1)
                    workbook.Worksheets.RemoveAt(existingIndex);
            }

            // Add new sheet
            int sheetIndex = workbook.Worksheets.Add();
            Worksheet summarySheet = workbook.Worksheets[sheetIndex];
            summarySheet.Name = "Summary";

            Cells sCells = summarySheet.Cells;
            sCells["A1"].PutValue("Cell Value Type");
            sCells["B1"].PutValue("Count");

            int row = 1;
            foreach (var kvp in counts)
            {
                sCells[row, 0].PutValue(kvp.Key.ToString());
                sCells[row, 1].PutValue(kvp.Value);
                row++;
            }

            // Auto-fit columns for better readability
            summarySheet.AutoFitColumns();
        }
    }
}