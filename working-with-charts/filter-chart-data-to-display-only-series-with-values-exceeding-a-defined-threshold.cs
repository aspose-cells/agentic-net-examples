// Title: Filter out Excel chart series whose maximum values are below a defined threshold using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# hide chart series when maximum value is below a threshold | filter Excel column chart series by max value using Aspose.Cells .NET | set Series.IsFiltered to true for low-value series in Aspose.Cells | calculate maximum value of a chart series range with Aspose.Cells API | export a filtered chart to PDF after hiding series in Aspose.Cells
// Tags: chart series max value filtering Aspose.Cells | Series.IsFiltered property Aspose.Cells | column chart series threshold handling Aspose.Cells | export chart to PDF Aspose.Cells | range-based max calculation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, populates category and series data, adds a column chart, and then iterates each series to compute its maximum numeric value via the underlying cell range. Series whose maximum does not exceed the defined threshold (25.0) are hidden by setting Series.IsFiltered = true. The workbook is saved and the filtered chart is exported to a PDF file.
class Program
{
    static void Main()
    {
        try
        {
            // Define the threshold for series values
            const double threshold = 25.0;

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data
            // Column A: Categories
            // Columns B, C, D: Different series
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Series 1");
            sheet.Cells["C1"].PutValue("Series 2");
            sheet.Cells["D1"].PutValue("Series 3");

            string[] categories = { "A", "B", "C", "D" };
            double[,] values = {
                { 10, 30, 5 },   // Row 2
                { 20, 15, 8 },   // Row 3
                { 35, 5, 12 },   // Row 4
                { 40, 25, 20 }   // Row 5
            };

            for (int i = 0; i < categories.Length; i++)
            {
                sheet.Cells[$"A{i + 2}"].PutValue(categories[i]);
                sheet.Cells[$"B{i + 2}"].PutValue(values[i, 0]);
                sheet.Cells[$"C{i + 2}"].PutValue(values[i, 1]);
                sheet.Cells[$"D{i + 2}"].PutValue(values[i, 2]);
            }

            // Add a column chart
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Add each series to the chart
            chart.NSeries.Add("B2:B5", true); // Series 1
            chart.NSeries.Add("C2:C5", true); // Series 2
            chart.NSeries.Add("D2:D5", true); // Series 3

            // Set the category (X‑axis) data
            chart.NSeries.CategoryData = "A2:A5";

            // Iterate over each series and filter based on the threshold
            for (int i = 0; i < chart.NSeries.Count; i++)
            {
                Series series = chart.NSeries[i];

                // The Values property contains a formula like "=Sheet1!$B$2:$B$5"
                // Remove the leading '=' if present to obtain a plain range address
                string rangeAddress = series.Values;
                if (rangeAddress.StartsWith("="))
                    rangeAddress = rangeAddress.Substring(1);

                // Create a range object for the series values
                Aspose.Cells.Range seriesRange = sheet.Cells.CreateRange(rangeAddress);

                double maxValue = double.MinValue;
                foreach (Cell cell in seriesRange)
                {
                    if (cell.Type == CellValueType.IsNumeric)
                    {
                        double val = cell.DoubleValue;
                        if (val > maxValue)
                            maxValue = val;
                    }
                }

                // If the maximum value does not exceed the threshold, hide the series
                if (maxValue <= threshold)
                {
                    series.IsFiltered = true;
                    Console.WriteLine($"Series {i + 1} filtered out (max value = {maxValue}).");
                }
                else
                {
                    Console.WriteLine($"Series {i + 1} kept (max value = {maxValue}).");
                }
            }

            // Save the workbook with the filtered chart
            string outputPath = "FilteredChartDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");

            // Export the chart to a PDF file to verify the visual result
            string pdfPath = "FilteredChartDemo.pdf";
            // Ensure the directory exists
            string pdfDir = Path.GetDirectoryName(Path.GetFullPath(pdfPath));
            if (!Directory.Exists(pdfDir))
                Directory.CreateDirectory(pdfDir);
            chart.ToPdf(pdfPath);
            Console.WriteLine($"Chart exported to PDF at '{Path.GetFullPath(pdfPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
