// Title: How to format the fourth series data labels in scientific notation using Aspose.Cells for C#
// Common Searches: Aspose.Cells C# how to apply scientific notation to a specific chart series data labels | set custom number format for the fourth series in an Excel column chart using Aspose.Cells | format chart data labels as 0.00E+00 in a .NET workbook with Aspose.Cells | change font style and color of data labels for a single series in Aspose.Cells chart | display high magnitude values in scientific notation on an Excel chart via Aspose.Cells API
// Tags: Aspose.Cells chart series number format | C# apply scientific notation to chart data labels | custom data label formatting for Excel chart series | fourth series label styling Aspose.Cells | Excel column chart data label font color C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ScientificNotationDataLabelsDemo
{
    // The example creates a workbook, adds four data series (including high‑magnitude values), builds a clustered column chart, enables data labels for all series, and then applies a custom scientific notation format ("0.00E+00") with bold dark‑red font to the data labels of the fourth series before saving the file as an XLSX workbook.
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

                // Populate header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["C1"].PutValue("Series 2");
                sheet.Cells["D1"].PutValue("Series 3");
                sheet.Cells["E1"].PutValue("Series 4 (High Magnitude)");

                // Populate sample data (4 categories, 4 series)
                string[] categories = { "Q1", "Q2", "Q3", "Q4" };
                double[] series1 = { 120, 150, 130, 160 };
                double[] series2 = { 80, 95, 85, 100 };
                double[] series3 = { 200, 210, 190, 205 };
                double[] series4 = { 1_200_000, 2_500_000, 3_750_000, 5_000_000 }; // high magnitude values

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = i + 2; // data starts at row 2
                    sheet.Cells[row, 0].PutValue(categories[i]);          // Column A
                    sheet.Cells[row, 1].PutValue(series1[i]);            // Column B
                    sheet.Cells[row, 2].PutValue(series2[i]);            // Column C
                    sheet.Cells[row, 3].PutValue(series3[i]);            // Column D
                    sheet.Cells[row, 4].PutValue(series4[i]);            // Column E
                }

                // Add a clustered column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Quarterly Sales Comparison";

                // Add the four series to the chart
                chart.NSeries.Add("B2:B5", true); // Series 1
                chart.NSeries.Add("C2:C5", true); // Series 2
                chart.NSeries.Add("D2:D5", true); // Series 3
                chart.NSeries.Add("E2:E5", true); // Series 4 (high magnitude)
                chart.NSeries.CategoryData = "A2:A5";

                // Enable data labels for all series and configure the fourth series
                for (int i = 0; i < chart.NSeries.Count; i++)
                {
                    Series series = chart.NSeries[i];
                    series.DataLabels.ShowValue = true; // show values for every series
                    series.DataLabels.Position = LabelPositionType.OutsideEnd;
                }

                // Apply scientific notation to the data labels of the fourth series (index 3)
                Series fourthSeries = chart.NSeries[3];
                DataLabels fourthDataLabels = fourthSeries.DataLabels;
                fourthDataLabels.NumberFormat = "0.00E+00"; // scientific notation
                fourthDataLabels.NumberFormatLinked = false; // ensure custom format is used
                // Optional: make the label font bold for visibility
                fourthDataLabels.Font.IsBold = true;
                fourthDataLabels.Font.Color = System.Drawing.Color.DarkRed;

                // Save the workbook
                string outputPath = "ScientificNotationDataLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The fourth series data labels are formatted in scientific notation.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
