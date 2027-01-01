using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SeriesVisibilityDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data with intentional gaps
                // Column A – Categories
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                // Column B – Series 1 (complete data)
                sheet.Cells["B1"].PutValue("Series1");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(130);
                sheet.Cells["B5"].PutValue(170);

                // Column C – Series 2 (incomplete data, one empty cell)
                sheet.Cells["C1"].PutValue("Series2");
                sheet.Cells["C2"].PutValue(80);
                sheet.Cells["C3"].PutValue(95);
                // C4 left empty intentionally
                sheet.Cells["C5"].PutValue(110);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Add both series to the chart
                chart.NSeries.Add("B2:B5", true); // Series 1
                chart.NSeries.Add("C2:C5", true); // Series 2

                // Set category (X‑axis) data
                chart.NSeries.CategoryData = "A2:A5";

                // Evaluate each series for data completeness and set visibility
                foreach (Series series in chart.NSeries)
                {
                    bool isComplete = IsSeriesDataComplete(sheet, series.Values);
                    
                    // Use reflection to set IsVisible if the property exists (covers different library versions)
                    var prop = series.GetType().GetProperty("IsVisible");
                    if (prop != null && prop.CanWrite)
                    {
                        prop.SetValue(series, isComplete);
                        Console.WriteLine($"Series \"{series.Name ?? "Unnamed"}\" data completeness: {isComplete}. Visibility set to {isComplete} via reflection.");
                    }
                    else
                    {
                        Console.WriteLine($"Series \"{series.Name ?? "Unnamed"}\" data completeness: {isComplete}. (IsVisible property not available in this version.)");
                    }
                }

                // Save the workbook
                string outFile = "SeriesVisibilityDemo.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Checks whether all cells in the given range contain a non‑empty value.
        /// </summary>
        /// <param name="sheet">Worksheet that holds the data.</param>
        /// <param name="rangeAddress">A string representing the range (e.g., "B2:B5").</param>
        /// <returns>True if every cell in the range has a value; otherwise false.</returns>
        private static bool IsSeriesDataComplete(Worksheet sheet, string rangeAddress)
        {
            if (string.IsNullOrWhiteSpace(rangeAddress))
                return false;

            // Resolve ambiguity with System.Range
            Aspose.Cells.Range range = sheet.Cells.CreateRange(rangeAddress);
            if (range == null)
                return false;

            foreach (Cell cell in range)
            {
                // Treat null or DBNull as empty
                if (cell.Value == null || cell.Value == DBNull.Value)
                    return false;

                // Treat empty strings or whitespace as empty
                if (cell.Type == CellValueType.IsString && string.IsNullOrWhiteSpace(cell.StringValue))
                    return false;
            }

            return true;
        }
    }
}