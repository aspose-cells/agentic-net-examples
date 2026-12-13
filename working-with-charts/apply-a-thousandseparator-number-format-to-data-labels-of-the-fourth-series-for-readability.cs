// Title: Format data labels of the fourth series with thousand separators in an Aspose.Cells column chart (C#)
// Common Searches: Aspose.Cells C# set thousand separator for specific chart series data labels | How to apply #,##0 number format to the fourth series in a column chart using Aspose.Cells | C# Aspose.Cells chart data label formatting for large numbers | Display commas in column chart series labels with Aspose.Cells API | Configure data label number format for a particular series in Aspose.Cells
// Tags: Aspose.Cells column chart series label formatting | chart data label number format customization | set DataLabels.NumberFormat for a specific series | position chart data labels inside column base | apply #,##0 format to chart series labels

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsThousandSeparatorDemo
{
    // The example creates a workbook with four data series, adds a column chart, enables data labels for the fourth series, sets the DataLabels.NumberFormat to "#,##0" to display thousand separators, positions the labels inside the column base, and saves the file as ChartWithThousandSeparator.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data for four series
                // Categories (X axis)
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["A5"].PutValue("Q4");

                // Series 1
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["B2"].PutValue(1234);
                sheet.Cells["B3"].PutValue(5678);
                sheet.Cells["B4"].PutValue(91011);
                sheet.Cells["B5"].PutValue(121314);

                // Series 2
                sheet.Cells["C1"].PutValue("Series 2");
                sheet.Cells["C2"].PutValue(2345);
                sheet.Cells["C3"].PutValue(6789);
                sheet.Cells["C4"].PutValue(101112);
                sheet.Cells["C5"].PutValue(131415);

                // Series 3
                sheet.Cells["D1"].PutValue("Series 3");
                sheet.Cells["D2"].PutValue(3456);
                sheet.Cells["D3"].PutValue(7890);
                sheet.Cells["D4"].PutValue(111213);
                sheet.Cells["D5"].PutValue(141516);

                // Series 4 (the one we will format)
                sheet.Cells["E1"].PutValue("Series 4");
                sheet.Cells["E2"].PutValue(4567);
                sheet.Cells["E3"].PutValue(8901);
                sheet.Cells["E4"].PutValue(121314);
                sheet.Cells["E5"].PutValue(151617);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Sales by Quarter";

                // Add the four series to the chart
                // The first parameter is the data range, the second indicates whether the data is in columns
                chart.NSeries.Add("B2:E5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Ensure we have at least four series
                if (chart.NSeries.Count < 4)
                {
                    Console.WriteLine("The chart does not contain four series. Exiting.");
                    return;
                }

                // Access the fourth series (index 3) and configure its data labels
                Series fourthSeries = chart.NSeries[3];
                DataLabels dataLabels = fourthSeries.DataLabels;

                // Show the value in the data label
                dataLabels.ShowValue = true;

                // Apply thousand‑separator number format
                // "#,##0" will display numbers like 1,234,567
                dataLabels.NumberFormat = "#,##0";

                // Optional: position the data labels inside the base of the column for better visibility
                dataLabels.Position = LabelPositionType.InsideBase;

                // Save the workbook
                string outputPath = "ChartWithThousandSeparator.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The fourth series data labels now use a thousand‑separator format.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
