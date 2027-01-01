// Title: Generate a column chart in Aspose.Cells for .NET by extracting numeric values from a mixed‑type worksheet column
// Common Searches: aspnet extract numeric cells from a column and use them as chart series in Aspose.Cells | c# create column chart with values from a worksheet column using Aspose.Cells NSeries.Values literal array | filter non‑numeric data in Excel column and build chart series with Aspose.Cells .NET | how to set category labels for a chart series programmatically in Aspose.Cells C#
// Tags: extract numeric values from worksheet column Aspose.Cells | create column chart from numeric series Aspose.Cells | set NSeries.Values literal array Aspose.Cells | generate category data for chart series Aspose.Cells | filter mixed data column for chart series C#

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartSeriesFromColumn
{
    // The example creates a new workbook, fills column A with mixed data, enumerates the column to collect only numeric cells, builds a literal array string for those numbers, adds a column chart, assigns the numeric array to the series values, generates sequential category labels, and saves the file as ChartSeriesFromColumn.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to output workbook
                string outputPath = "ChartSeriesFromColumn.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate column A with mixed data (numeric and non‑numeric)
                sheet.Cells["A1"].PutValue("Header");
                sheet.Cells["A2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Text");
                sheet.Cells["A4"].PutValue(25.5);
                sheet.Cells["A5"].PutValue(40);
                sheet.Cells["A6"].PutValue(DateTime.Now); // non‑numeric
                sheet.Cells["A7"].PutValue(15);

                // Enumerate column A and collect only numeric entries
                List<double> numericValues = new List<double>();
                int maxRow = sheet.Cells.MaxDataRow; // last row with data in the sheet
                for (int row = 0; row <= maxRow; row++)
                {
                    Cell cell = sheet.Cells[row, 0]; // column 0 = A
                    if (cell != null && cell.Type == CellValueType.IsNumeric)
                    {
                        numericValues.Add(cell.DoubleValue);
                    }
                }

                if (numericValues.Count == 0)
                {
                    Console.WriteLine("No numeric values found in column A. Exiting.");
                    return;
                }

                // Prepare a literal array string for the series values, e.g. "{10,25.5,40,15}"
                string seriesValuesLiteral = "={" + string.Join(",", numericValues) + "}";

                // Add a simple column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Add a new series to the chart using the literal array as its values
                // The first parameter is a dummy range; we will replace the values afterwards.
                chart.NSeries.Add("A1:A1", true);
                Series series = chart.NSeries[0];
                series.Values = seriesValuesLiteral;
                series.Name = "Numeric Values from Column A";

                // Optionally set category labels (e.g., 1,2,3,...)
                List<int> categories = new List<int>();
                for (int i = 1; i <= numericValues.Count; i++)
                    categories.Add(i);
                string categoryDataLiteral = "={" + string.Join(",", categories) + "}";
                // Set category data on the SeriesCollection, not on the individual Series
                chart.NSeries.CategoryData = categoryDataLiteral;

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Chart series created from column A.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
