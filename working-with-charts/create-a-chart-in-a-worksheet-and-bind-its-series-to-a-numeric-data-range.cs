// Title: Generate a column chart in an Aspose.Cells worksheet and bind its numeric series to a cell range using C#
// Common Searches: how to add a column chart and bind series to a range using Aspose.Cells C# | Aspose.Cells C# bind numeric series to chart from A1:B5 | set category axis labels from cells in an Aspose.Cells chart C# | create chart with multiple series from worksheet data Aspose.Cells .NET | save workbook with chart to XLSX using Aspose.Cells C#
// Tags: create column chart Aspose.Cells C# | link chart series with cell range Aspose.Cells | assign category axis data Aspose.Cells chart | populate worksheet cells for chart data Aspose.Cells | export workbook with chart to XLSX Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartWithNumericSeries
{
    // The example creates a new workbook, fills columns A and B with numeric values and column C with month labels, adds a column chart to the worksheet, links the chart's two series to the range A1:B5 (by column), assigns the category axis data from C1:C5, names each series, sets a chart title, and saves the file as ChartWithNumericSeries.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate numeric data for two series.
                // Series 1 values in column A, Series 2 values in column B.
                // Category labels (optional) in column C.
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["A3"].PutValue(30);
                worksheet.Cells["A4"].PutValue(40);
                worksheet.Cells["A5"].PutValue(50);

                worksheet.Cells["B1"].PutValue(15);
                worksheet.Cells["B2"].PutValue(25);
                worksheet.Cells["B3"].PutValue(35);
                worksheet.Cells["B4"].PutValue(45);
                worksheet.Cells["B5"].PutValue(55);

                worksheet.Cells["C1"].PutValue("Jan");
                worksheet.Cells["C2"].PutValue("Feb");
                worksheet.Cells["C3"].PutValue("Mar");
                worksheet.Cells["C4"].PutValue("Apr");
                worksheet.Cells["C5"].PutValue("May");

                // Add a column chart to the worksheet.
                // Parameters: ChartType, topRow, leftColumn, bottomRow, rightColumn
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = worksheet.Charts[chartIndex];

                // Bind the chart series to the numeric data range.
                // The range "A1:B5" contains two series (A and B columns).
                // The second argument 'true' indicates that data is plotted by column.
                chart.NSeries.Add("A1:B5", true);

                // Optionally set category (X‑axis) data to the labels in column C.
                chart.NSeries.CategoryData = "C1:C5";

                // Give each series a name (optional).
                chart.NSeries[0].Name = "Series 1";
                chart.NSeries[1].Name = "Series 2";

                // Set a chart title.
                chart.Title.Text = "Sample Numeric Data Chart";

                // Save the workbook to a file.
                string outputPath = "ChartWithNumericSeries.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Chart created and saved successfully to '{outputPath}'.");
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
