// Title: Apply a custom currency number format to the data labels of the first series in an Aspose.Cells column chart (C#)
// Common Searches: Aspose.Cells C# set custom currency format for chart series data labels | How to format data labels as currency in an Aspose.Cells column chart | Disable linked number format for chart data labels using Aspose.Cells .NET | C# example for applying number format to first series data labels in Excel chart | Aspose.Cells chart data label positioning and custom number format tutorial
// Tags: chart series data label currency format Aspose.Cells | apply custom number format to chart data labels C# | unlink data label formatting from cell format Aspose.Cells | position column chart data labels outside end Aspose.Cells | format first series data labels as currency in Excel using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ApplyCurrencyFormatToDataLabels
{
    // The example creates a workbook, adds quarterly revenue data, inserts a column chart, accesses the first series, enables data labels, applies a custom currency format "$#,##0.00" while turning off linked formatting, sets the label position to OutsideEnd, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                sheet.Cells["B1"].PutValue("Revenue");
                sheet.Cells["B2"].PutValue(12500.75);
                sheet.Cells["B3"].PutValue(15800.30);
                sheet.Cells["B4"].PutValue(13250.00);
                sheet.Cells["B5"].PutValue(17000.90);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Quarterly Revenue";

                // Set the data source for the series
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Access the first series (index 0)
                Series firstSeries = chart.NSeries[0];

                // Enable data labels by configuring the DataLabels object
                DataLabels dataLabels = firstSeries.DataLabels;
                dataLabels.ShowValue = true;               // Show the value in each label
                dataLabels.NumberFormat = "$#,##0.00";     // Custom currency format
                dataLabels.NumberFormatLinked = false;     // Use the custom format, not the cell's format
                dataLabels.Position = LabelPositionType.OutsideEnd; // Optional positioning

                // Save the workbook to a file
                string outputPath = "ChartWithCurrencyDataLabels.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
