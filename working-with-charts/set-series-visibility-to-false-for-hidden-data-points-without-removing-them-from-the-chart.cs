// Title: Hide a chart series whose source column is hidden in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells hide chart series when source column is hidden | How to filter out a series in an Aspose.Cells chart without deleting it | Set Series.IsFiltered based on hidden worksheet column using Aspose.Cells | Detect hidden columns and hide corresponding chart series programmatically in C# | Aspose.Cells chart hide series linked to hidden column example
// Tags: Series.IsFiltered property usage Aspose.Cells C# | hidden column detection Aspose.Cells workbook | programmatic chart series visibility control | Aspose.Cells chart series filtering | C# Excel chart hide series without removal

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SeriesVisibilityDemo
{
    // The example creates a workbook, hides column B, adds a column chart bound to columns B and C, then iterates through each series, checks if its source column is hidden via Cells.IsColumnHidden, and sets Series.IsFiltered to true for hidden columns to hide the series while keeping it in the NSeries collection, finally saving the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Populate sample data
            // ------------------------------------------------------------
            // Header row
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Series 1");
            sheet.Cells["C1"].PutValue("Series 2");

            // Data rows
            string[] categories = { "Jan", "Feb", "Mar", "Apr", "May" };
            int[] series1 = { 10, 20, 30, 40, 50 };
            int[] series2 = { 15, 25, 35, 45, 55 };

            for (int i = 0; i < categories.Length; i++)
            {
                int row = i + 2; // Excel rows are 1‑based; we start at row 2
                sheet.Cells[$"A{row}"].PutValue(categories[i]);
                sheet.Cells[$"B{row}"].PutValue(series1[i]);
                sheet.Cells[$"C{row}"].PutValue(series2[i]);
            }

            // ------------------------------------------------------------
            // 2. Hide the column that contains Series 1 (column B)
            // ------------------------------------------------------------
            // Hiding a column does NOT delete the data – it only makes the column invisible.
            // The chart will still have a reference to the hidden cells.
            sheet.Cells.HideColumn(1); // Column index is zero‑based (0 = A, 1 = B)

            // ------------------------------------------------------------
            // 3. Add a chart and bind the data
            // ------------------------------------------------------------
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
            Chart chart = sheet.Charts[chartIndex];

            // Add two series: first from column B, second from column C
            chart.NSeries.Add("B2:B6", true); // Series 1 (hidden column)
            chart.NSeries.Add("C2:C6", true); // Series 2 (visible column)

            // Set the category (X‑axis) data
            chart.NSeries.CategoryData = "A2:A6";

            // ------------------------------------------------------------
            // 4. Set series visibility based on hidden data columns
            // ------------------------------------------------------------
            // The Series.IsFiltered property hides an entire series from the chart
            // without removing it from the NSeries collection.
            for (int i = 0; i < chart.NSeries.Count; i++)
            {
                Series series = chart.NSeries[i];

                // The Values property contains the address of the source range (e.g. "B2:B6")
                string sourceRange = series.Values; // e.g. "B2:B6"
                if (string.IsNullOrEmpty(sourceRange))
                {
                    // If Values is not set, fall back to the series' internal data source
                    // (this situation is rare for the demo, but we guard against it)
                    continue;
                }

                // Extract the column letter from the address (first character before the row number)
                // Example: "B2:B6" -> "B"
                string columnLetter = sourceRange.Split(':')[0].TrimStart('$')[0].ToString();

                // Convert column letter to zero‑based index (A=0, B=1, …)
                int columnIndex = columnLetter[0] - 'A';

                // Check if the column is hidden
                bool isColumnHidden = sheet.Cells.IsColumnHidden(columnIndex);

                // If the source column is hidden, hide the series in the chart
                if (isColumnHidden)
                {
                    series.IsFiltered = true; // Series will not be displayed
                    Console.WriteLine($"Series {i + 1} (source column {columnLetter}) is hidden and has been filtered out of the chart.");
                }
                else
                {
                    series.IsFiltered = false; // Ensure visible series stay visible
                    Console.WriteLine($"Series {i + 1} (source column {columnLetter}) remains visible.");
                }
            }

            // ------------------------------------------------------------
            // 5. Save the workbook
            // ------------------------------------------------------------
            string outputPath = "SeriesVisibilityDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
    }
}
