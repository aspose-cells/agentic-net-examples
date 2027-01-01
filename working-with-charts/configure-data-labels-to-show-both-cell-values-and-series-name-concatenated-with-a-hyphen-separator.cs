// Title: Configure Aspose.Cells chart data labels to show series name and cell value with a hyphen separator in C#
// Common Searches: Aspose.Cells C# display series name and value together in column chart data labels | set custom separator for chart data labels using Aspose.Cells .NET | show both series name and cell value in Excel chart labels with hyphen separator in C# | Aspose.Cells data labels ShowSeriesName and ShowValue with custom separator | position data labels inside base of column chart using Aspose.Cells
// Tags: Aspose.Cells chart data label formatting | C# column chart series name and value | custom data label separator hyphen | DataLabels ShowSeriesName ShowValue | LabelPositionType InsideBase Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DataLabelsSeriesNameValue
{
    // The example creates a workbook, adds sample data, inserts a column chart, and configures the series' DataLabels to automatically display both the cell value and the series name separated by a hyphen, with labels positioned inside the base of each column, then saves the file as an .xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data
            // Categories (X axis)
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["A4"].PutValue("C");

            // Series values (Y axis)
            sheet.Cells["B1"].PutValue("Series 1");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);

            // Add a column chart
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data source for the chart
            // Values are in B2:B4, categories are in A2:A4
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Access the first series
            Series series = chart.NSeries[0];

            // Configure DataLabels to show both the cell value and the series name
            DataLabels dataLabels = series.DataLabels;

            // Enable automatic text generation based on the Show* flags
            dataLabels.IsAutoText = true;

            // Show the cell value
            dataLabels.ShowValue = true;

            // Show the series name
            dataLabels.ShowSeriesName = true;

            // Use a custom separator (hyphen) between the parts
            dataLabels.SeparatorType = DataLabelsSeparatorType.Custom;
            dataLabels.SeparatorValue = "-";

            // Optional: position the labels inside the base of the column
            dataLabels.Position = LabelPositionType.InsideBase;

            // Save the workbook
            string outputPath = "DataLabelsSeriesNameValue.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to {outputPath}");
        }
    }
}
