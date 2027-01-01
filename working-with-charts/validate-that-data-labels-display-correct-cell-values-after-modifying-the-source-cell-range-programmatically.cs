// Title: How to verify that Aspose.Cells chart data labels reflect changes in linked source cells (C#)
// Common Searches: Aspose.Cells C# validate chart data labels after updating linked source cells | check if Excel chart data labels show updated cell values using Aspose.Cells | programmatically modify linked source range for chart data labels in Aspose.Cells .NET | retrieve chart point data label text in Aspose.Cells for .NET | Aspose.Cells column chart data label linked to cell range validation example
// Tags: Aspose.Cells linked source range for chart data labels | update chart label source cells with Aspose.Cells | column chart series data label verification Aspose.Cells | access chart point data label via reflection .NET | Excel workbook calculation refreshes chart labels Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DataLabelsValidation
{
    // The example creates a workbook, populates categories, values, and custom label texts, adds a column chart bound to the values, configures data labels to use a linked source range, validates that the displayed labels match the source cells, updates the linked cells, recalculates, validates again, and saves the workbook for visual inspection.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Populate source data and linked label data
                // -------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(100);
                sheet.Cells["B3"].PutValue(200);
                sheet.Cells["B4"].PutValue(300);

                sheet.Cells["C1"].PutValue("Label");
                sheet.Cells["C2"].PutValue("One Hundred");
                sheet.Cells["C3"].PutValue("Two Hundred");
                sheet.Cells["C4"].PutValue("Three Hundred");

                // -------------------------------------------------
                // 2. Create a column chart and bind the data series
                // -------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // -------------------------------------------------
                // 3. Configure data labels to show linked cell range
                // -------------------------------------------------
                Series series = chart.NSeries[0];
                series.DataLabels.ShowValue = false;
                series.DataLabels.ShowCellRange = true;
                series.DataLabels.LinkedSource = "C2:C4";
                series.DataLabels.Font.Color = Color.Blue;

                // -------------------------------------------------
                // 4. Initial calculation and validation
                // -------------------------------------------------
                workbook.CalculateFormula();

                Console.WriteLine("=== Initial validation of data labels ===");
                ValidateDataLabels(series, sheet, "C2:C4");

                // -------------------------------------------------
                // 5. Modify the source label range programmatically
                // -------------------------------------------------
                sheet.Cells["C2"].PutValue("Hundred");
                sheet.Cells["C3"].PutValue("Two Hundred Updated");
                sheet.Cells["C4"].PutValue("Three Hundred Updated");

                workbook.CalculateFormula();

                Console.WriteLine("\n=== Validation after modifying source label range ===");
                ValidateDataLabels(series, sheet, "C2:C4");

                // -------------------------------------------------
                // 6. Save the workbook for visual inspection (optional)
                // -------------------------------------------------
                string outFile = "DataLabelsValidation.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <param name="series">Chart series to validate.</param>
        /// <param name="sheet">Worksheet containing the source cells.</param>
        /// <param name="sourceRange">Range in A1 style (e.g., "C2:C4").</param>
        private static void ValidateDataLabels(Series series, Worksheet sheet, string sourceRange)
        {
            try
            {
                // Parse the source range (e.g., "C2:C4") into start and end cells
                string[] parts = sourceRange.Split(':');
                if (parts.Length != 2)
                {
                    Console.WriteLine("Invalid source range format.");
                    return;
                }

                CellArea startArea = CellArea.CreateCellArea(parts[0], parts[0]);
                CellArea endArea = CellArea.CreateCellArea(parts[1], parts[1]);

                int startRow = startArea.StartRow;
                int startColumn = startArea.StartColumn;

                // Iterate through each point in the series
                for (int i = 0; i < series.Points.Count; i++)
                {
                    // Expected label text from the linked source cell
                    string expected = sheet.Cells[startRow + i, startColumn].StringValue;

                    // Actual label text displayed on the chart (if supported)
                    string actual = GetDataLabelText(series, i);

                    bool match = string.Equals(expected, actual, StringComparison.Ordinal);
                    Console.WriteLine($"Point {i + 1}: Expected = \"{expected}\", Actual = \"{actual}\" => {(match ? "PASS" : "FAIL")}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Validation error: {ex.Message}");
            }
        }

        /// <summary>
        /// Retrieves the text of a data label for a given point index.
        /// If the API version does not expose the DataLabel property, an empty string is returned.
        /// </summary>
        private static string GetDataLabelText(Series series, int pointIndex)
        {
            try
            {
                // Some Aspose.Cells versions expose DataLabel via ChartPoint.
                // Guard against missing members using reflection.
                var point = series.Points[pointIndex];
                var dataLabelProp = point.GetType().GetProperty("DataLabel");
                if (dataLabelProp != null)
                {
                    var dataLabel = dataLabelProp.GetValue(point);
                    var textProp = dataLabel?.GetType().GetProperty("Text");
                    return textProp?.GetValue(dataLabel)?.ToString() ?? string.Empty;
                }
            }
            catch
            {
                // Swallow any reflection errors; return empty string.
            }

            return string.Empty;
        }
    }
}
