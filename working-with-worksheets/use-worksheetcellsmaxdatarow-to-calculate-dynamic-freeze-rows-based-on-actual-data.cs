using System;
using System.IO;
using Aspose.Cells;

namespace DynamicFreezeRowsDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the demo.
        /// The program loads an Excel file (or creates a sample one if none is supplied),
        /// determines the last row that contains data using Worksheet.Cells.MaxDataRow,
        /// and freezes all rows above that row so that the data area stays visible while scrolling.
        /// The resulting workbook is saved as "Result.xlsx" in the same folder as the executable.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line argument: path to the source Excel file.
        /// If omitted, a temporary workbook with sample data is generated.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                string sourcePath = args.Length > 0 ? args[0] : null;
                Workbook workbook;
                string workingFolder = AppDomain.CurrentDomain.BaseDirectory;

                if (!string.IsNullOrEmpty(sourcePath) && File.Exists(sourcePath))
                {
                    Console.WriteLine($"Loading workbook from \"{sourcePath}\"...");
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    Console.WriteLine("No valid source file supplied. Creating a sample workbook in memory...");
                    workbook = CreateSampleWorkbook();
                }

                // Assume we work with the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Console.WriteLine($"Processing worksheet \"{sheet.Name}\"...");

                // Determine the last row that actually contains data.
                // MaxDataRow returns the zero‑based index of the last row with data,
                // or -1 if the sheet is completely empty.
                int maxDataRow = sheet.Cells.MaxDataRow;
                Console.WriteLine($"Maximum data row index (zero‑based): {maxDataRow}");

                if (maxDataRow >= 0)
                {
                    // Freeze all rows up to and including the max data row.
                    // FreezePanes expects the row/column where the split occurs.
                    // To freeze rows 0..maxDataRow we set the split at row = maxDataRow + 1.
                    int freezeRow = maxDataRow + 1; // row index where the lower pane starts
                    int freezeColumn = 0; // no column freeze

                    // The last two parameters specify how many rows/columns remain visible
                    // in the top‑left pane. They must be <= the split position.
                    sheet.FreezePanes(freezeRow, freezeColumn, freezeRow, freezeColumn);
                    Console.WriteLine($"Applied FreezePanes at row {freezeRow} (freezing {freezeRow} rows).");
                }
                else
                {
                    Console.WriteLine("Worksheet contains no data. Skipping FreezePanes.");
                }

                // Save the result
                string resultPath = Path.Combine(workingFolder, "Result.xlsx");
                workbook.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{resultPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data for demonstration purposes.
        /// </summary>
        /// <returns>A Workbook instance containing sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleData";

            // Populate some rows with data
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["A2"].PutValue("Apples");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["A3"].PutValue("Bananas");
            ws.Cells["B3"].PutValue(85);
            ws.Cells["A4"].PutValue("Cherries");
            ws.Cells["B4"].PutValue(60);
            ws.Cells["A5"].PutValue("Dates");
            ws.Cells["B5"].PutValue(30);

            // Add a total row with a formula
            ws.Cells["A6"].PutValue("Total");
            ws.Cells["B6"].Formula = "=SUM(B2:B5)";

            // Calculate formulas so the total value is stored
            wb.CalculateFormula();

            return wb;
        }
    }
}