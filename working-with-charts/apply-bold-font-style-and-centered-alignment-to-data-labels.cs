// Title: How to make chart data labels bold and centered in an Aspose.Cells .NET column chart
// Common Searches: Aspose.Cells C# set data label font to bold in column chart | center data labels vertically and horizontally using Aspose.Cells .NET | apply bold style to series data labels in an Excel chart with Aspose.Cells | format chart data labels font size and alignment in C# Aspose.Cells example | Aspose.Cells chart label formatting tutorial for .xlsx files
// Tags: aspocells chart data label bold formatting | aspocells data label center alignment .net | c# column chart series label styling aspocells | excel xlsx chart label font customization aspocells | aspocells apply font settings to series labels

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace DataLabelsFormattingDemo
{
    // The example creates a workbook, adds a column chart, enables data labels for the first series, then sets the label font to bold, black, size 12 and centers the text horizontally and vertically before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["A5"].PutValue("D");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);
                sheet.Cells["B5"].PutValue(40);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Access the first series
                Series series = chart.NSeries[0];

                // Enable data labels for the series
                series.DataLabels.ShowValue = true;

                // Apply bold font style to all data labels
                series.DataLabels.Font.IsBold = true;
                // Optionally change the font color or size
                series.DataLabels.Font.Color = Color.Black;
                series.DataLabels.Font.Size = 12;

                // Center align the text inside each data label
                series.DataLabels.TextHorizontalAlignment = TextAlignmentType.Center;
                series.DataLabels.TextVerticalAlignment = TextAlignmentType.Center;

                // Apply the font changes to all child nodes (required for some versions)
                series.DataLabels.ApplyFont();

                // Save the workbook
                string outputPath = "DataLabelsBoldCentered.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Data labels are now bold and centered.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
