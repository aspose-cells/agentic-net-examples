// Title: Refresh all Waterfall chart data sources after a bulk data import using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells update data range for every Waterfall chart in a workbook | programmatically reset Waterfall chart series after clearing worksheet cells with Aspose.Cells | bulk import data then refresh Excel Waterfall charts using Aspose.Cells .NET | set category axis range for Waterfall charts after data reload in C# | iterate worksheets to reassign Waterfall chart source range with Aspose.Cells
// Tags: Aspose.Cells NSeries.Add for Waterfall charts | C# refresh Waterfall chart data source | bulk Excel data import with Aspose.Cells | programmatic chart category range assignment | iterate worksheets to update chart series .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace WaterfallChartUpdater
{
    // The example loads an Excel workbook, optionally clears each worksheet, writes headers and sample data, computes absolute data and category ranges, then loops through all worksheets and their charts. For each Waterfall chart it clears existing series, adds the new data range with vertical orientation, sets the category (X‑axis) range, forces formula recalculation, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // -----------------------------------------------------------------
                // STEP 1: Bulk data import (example: fill range A2:B20 with sample data)
                // In a real scenario replace this block with actual import logic.
                // -----------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    // Clear previous data (optional)
                    ws.Cells.Clear();

                    // Write headers
                    ws.Cells["A1"].PutValue("Category");
                    ws.Cells["B1"].PutValue("Value");

                    // Populate 20 rows of sample data
                    for (int i = 0; i < 20; i++)
                    {
                        ws.Cells[i + 1, 0].PutValue($"Item {i + 1}");
                        ws.Cells[i + 1, 1].PutValue((i + 1) * 10);
                    }
                }

                // -----------------------------------------------------------------
                // STEP 2: Update data source of all Waterfall charts
                // -----------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    // Determine the data range that was just filled
                    string dataRange = GetDataRange(ws);
                    string categoryRange = GetCategoryRange(ws);

                    // Iterate through each chart in the worksheet
                    for (int i = 0; i < ws.Charts.Count; i++)
                    {
                        Chart chart = ws.Charts[i];

                        // Process only Waterfall charts
                        if (chart.Type == ChartType.Waterfall)
                        {
                            Console.WriteLine($"Updating Waterfall chart on sheet \"{ws.Name}\" (Chart index {i})");

                            // Clear existing series
                            chart.NSeries.Clear();

                            // Set the new data range for the chart
                            // For Waterfall charts the series are usually vertical (isVertical = true)
                            chart.NSeries.Add(dataRange, true);

                            // Set the category (X‑axis) data
                            chart.NSeries.CategoryData = categoryRange;

                            // Optional: force recalculation of formulas (if any)
                            workbook.CalculateFormula();
                        }
                    }
                }

                // Save the updated workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Constructs an absolute cell range string (e.g., "$A$2:$B$21") that covers all used data
        /// in the worksheet, excluding the header row (assumed to be row 0).
        /// </summary>
        private static string GetDataRange(Worksheet ws)
        {
            // Determine the last row/column that contain data
            int maxRow = ws.Cells.MaxDataRow;      // zero‑based index
            int maxCol = ws.Cells.MaxDataColumn;   // zero‑based index

            // Data starts from row 1 (second row) because row 0 holds headers
            int startRow = 1;
            int startCol = 0; // column A

            // Build the address strings
            string startAddress = CellsHelper.CellIndexToName(startRow, startCol);
            string endAddress = CellsHelper.CellIndexToName(maxRow, maxCol);

            // Return absolute range (e.g., "$A$2:$B$21")
            return $"${startAddress}:${endAddress}";
        }

        /// <summary>
        /// Constructs an absolute range string for the category (X‑axis) values.
        /// Assumes the first column contains category labels.
        /// </summary>
        private static string GetCategoryRange(Worksheet ws)
        {
            int maxRow = ws.Cells.MaxDataRow;
            int startRow = 1; // skip header
            int categoryCol = 0; // column A

            string startAddress = CellsHelper.CellIndexToName(startRow, categoryCol);
            string endAddress = CellsHelper.CellIndexToName(maxRow, categoryCol);

            return $"${startAddress}:${endAddress}";
        }
    }
}
