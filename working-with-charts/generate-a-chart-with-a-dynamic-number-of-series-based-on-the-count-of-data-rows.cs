// Title: Create a column chart with a variable number of series based on worksheet rows using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add chart series for each data row dynamically | how to generate column chart with series names from first column using Aspose.Cells | C# Aspose.Cells loop through rows to add NSeries to chart | set chart category range and series range programmatically Aspose.Cells | dynamic chart series count based on MaxDataRow Aspose.Cells example
// Tags: add dynamic NSeries Aspose.Cells C# | column chart from worksheet rows Aspose.Cells | set series name from first column Aspose.Cells | use MaxDataRow to determine chart series count | customize chart markers Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DynamicChartSeriesDemo
{
    // The sample creates a new workbook, fills it with category headers and series data, uses MaxDataRow to find the last data row, adds a column chart, assigns the category range, then iterates over each data row to add a series with NSeries.Add, sets each series name from column A, applies a circular marker style, adds a chart title, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // Sample data layout:
                // Row 0 (index 0)   : Category headers (e.g., Q1, Q2, Q3)
                // Row 1..N          : Series names in column A and values in columns B..D
                // ------------------------------------------------------------
                // Header (categories)
                sheet.Cells["B1"].PutValue("Q1");
                sheet.Cells["C1"].PutValue("Q2");
                sheet.Cells["D1"].PutValue("Q3");

                // Series 1
                sheet.Cells["A2"].PutValue("Series A");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["C2"].PutValue(20);
                sheet.Cells["D2"].PutValue(30);

                // Series 2
                sheet.Cells["A3"].PutValue("Series B");
                sheet.Cells["B3"].PutValue(15);
                sheet.Cells["C3"].PutValue(25);
                sheet.Cells["D3"].PutValue(35);

                // Series 3 (you can add more rows to test dynamic behavior)
                sheet.Cells["A4"].PutValue("Series C");
                sheet.Cells["B4"].PutValue(12);
                sheet.Cells["C4"].PutValue(22);
                sheet.Cells["D4"].PutValue(32);

                // Determine the last row that contains data (excluding the header row)
                int maxDataRow = sheet.Cells.MaxDataRow; // zero‑based index
                int firstSeriesRow = 1; // row index where series data starts (row 2 in Excel)

                // Add a chart to the worksheet
                // Parameters: ChartType, topRow, leftColumn, bottomRow, rightColumn
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 26, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the category (X‑axis) data – the header row (B1:D1)
                chart.NSeries.CategoryData = "B1:D1";

                // Loop through each data row and add a series dynamically
                for (int row = firstSeriesRow; row <= maxDataRow; row++)
                {
                    // Build the address of the values for this series (e.g., B2:D2)
                    string valuesRange = $"B{row + 1}:D{row + 1}";

                    // Add the series. The second argument (isVertical) is false because we are adding a row‑wise series.
                    chart.NSeries.Add(valuesRange, false);

                    // Retrieve the series we just added (it will be the last one in the collection)
                    Series series = chart.NSeries[chart.NSeries.Count - 1];

                    // Set the series name from column A of the same row
                    series.Name = sheet.Cells[row, 0].StringValue;

                    // Optional: customize series appearance (example: set marker style)
                    series.Marker.MarkerStyle = ChartMarkerType.Circle;
                }

                // Optional: set a title for the chart
                chart.Title.Text = "Dynamic Series Chart";

                // Save the workbook
                string outputPath = "DynamicSeriesChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
