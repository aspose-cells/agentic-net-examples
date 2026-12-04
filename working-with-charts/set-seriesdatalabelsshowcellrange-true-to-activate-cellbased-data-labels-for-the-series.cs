// Title: Enable cell‑based data labels for a chart series using Series.DataLabels.ShowCellRange in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# enable ShowCellRange for chart series data labels | display custom text from worksheet cells as chart data labels in Aspose.Cells | link a worksheet range to a chart series' data labels using Aspose.Cells .NET | apply blue bold font to cell‑based data labels in an Aspose.Cells column chart | example of using Series.DataLabels.ShowCellRange property in C#
// Tags: chart series cell‑based data labels Aspose.Cells | custom label range linking Aspose.Cells chart | chart data label font styling Aspose.Cells | column chart data labels from worksheet cells | Aspose.Cells C# chart label configuration

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DataLabelsShowCellRangeDemo
{
    // The example creates a workbook, fills cells with categories, values, and custom label text, adds a column chart, sets the series values and categories, enables numeric values and cell‑based data labels, links the labels to range C2:C3, applies blue bold font styling, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // Populate sample data for the chart
                // -------------------------------------------------
                // Category column
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["A2"].PutValue("A");
                worksheet.Cells["A3"].PutValue("B");

                // Value column (numeric data for the series)
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["B2"].PutValue(100);
                worksheet.Cells["B3"].PutValue(200);

                // Custom label column – this range will be used as cell‑based data labels
                worksheet.Cells["C1"].PutValue("Label");
                worksheet.Cells["C2"].PutValue("100 units");
                worksheet.Cells["C3"].PutValue("200 units");

                // -------------------------------------------------
                // Add a column chart to the worksheet
                // -------------------------------------------------
                // Parameters: chart type, upper‑left row, upper‑left column, lower‑right row, lower‑right column
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = worksheet.Charts[chartIndex];

                // Define the data range for the series (values) and the category axis
                chart.NSeries.Add("B2:B3", true);          // Values
                chart.NSeries.CategoryData = "A2:A3";      // Categories

                // -------------------------------------------------
                // Configure data labels for the first series
                // -------------------------------------------------
                Series series = chart.NSeries[0];

                // Show the numeric value (optional, demonstrates combined usage)
                series.DataLabels.ShowValue = true;

                // Activate cell‑based data labels
                series.DataLabels.ShowCellRange = true;

                // Link the data labels to the custom label range (C2:C3)
                series.DataLabels.LinkedSource = "C2:C3";

                // Optional styling for the data labels
                series.DataLabels.Font.Color = Color.Blue;
                series.DataLabels.Font.Size = 10;
                series.DataLabels.Font.IsBold = true;

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                string outputPath = "DataLabelsShowCellRangeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
