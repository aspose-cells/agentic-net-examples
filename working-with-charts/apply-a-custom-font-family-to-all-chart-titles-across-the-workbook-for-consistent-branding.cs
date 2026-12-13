// Title: Set a custom brand font for every chart title in an Excel workbook using Aspose.Cells for .NET
// Common Searches: c# aspocells set custom font for all chart titles in a workbook | how to change chart title font family across multiple worksheets with Aspose.Cells | bulk update Excel chart titles to use company brand font using Aspose.Cells .NET | iterate through charts and apply title font size color bold Aspose.Cells example
// Tags: chart title font Aspose.Cells | set chart title font family .NET | bulk chart title formatting Excel | apply brand font to Excel charts | iterate worksheets charts Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ApplyCustomFontToChartTitles
{
    // The sample loads an Excel workbook, defines a brand font family, and loops through each worksheet and its charts. For every chart title it ensures visibility and applies the custom font name, size, color, and bold style before saving the workbook. If the source file is missing, a sample workbook with column and line charts is created automatically.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line arguments:
        /// args[0] – path to the source workbook (e.g., "input.xlsx").
        /// args[1] – path where the modified workbook will be saved (e.g., "output.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Define default file names
            string sourcePath = args.Length > 0 ? args[0] : "input.xlsx";
            string destinationPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Verify that the source file exists; if not, create a sample workbook with charts.
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Source file \"{sourcePath}\" not found. Creating a sample workbook.");
                try
                {
                    CreateSampleWorkbook(sourcePath);
                    Console.WriteLine($"Sample workbook created at \"{sourcePath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to create sample workbook:");
                    Console.WriteLine(ex.Message);
                    return;
                }
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);

                // Define the custom font family you want to apply
                const string customFontFamily = "MyBrandFont";

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all charts in the current worksheet
                    foreach (Chart chart in sheet.Charts)
                    {
                        // Ensure the title object exists and is visible
                        if (chart.Title != null)
                        {
                            chart.Title.IsVisible = true;

                            // Apply the custom font family
                            chart.Title.Font.Name = customFontFamily;

                            // Optionally, set other font attributes for consistency
                            chart.Title.Font.Size = 14;               // Example size
                            chart.Title.Font.Color = Color.Black;    // Example color
                            chart.Title.Font.IsBold = true;          // Correct property for bold
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(destinationPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with updated chart titles to \"{destinationPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">Full path where the sample workbook will be saved.</param>
        private static void CreateSampleWorkbook(string filePath)
        {
            // Initialize a new workbook
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Series 1");
            ws.Cells["C1"].PutValue("Series 2");

            ws.Cells["A2"].PutValue("Q1");
            ws.Cells["A3"].PutValue("Q2");
            ws.Cells["A4"].PutValue("Q3");

            ws.Cells["B2"].PutValue(120);
            ws.Cells["B3"].PutValue(150);
            ws.Cells["B4"].PutValue(180);

            ws.Cells["C2"].PutValue(80);
            ws.Cells["C3"].PutValue(130);
            ws.Cells["C4"].PutValue(170);

            // Add a column chart
            int colChartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart colChart = ws.Charts[colChartIdx];
            colChart.NSeries.Add("B2:C4", true);
            colChart.NSeries.CategoryData = "A2:A4";
            colChart.Title.Text = "Quarterly Sales";
            colChart.Title.IsVisible = true;

            // Add a line chart
            int lineChartIdx = ws.Charts.Add(ChartType.Line, 22, 0, 35, 8);
            Chart lineChart = ws.Charts[lineChartIdx];
            lineChart.NSeries.Add("B2:C4", true);
            lineChart.NSeries.CategoryData = "A2:A4";
            lineChart.Title.Text = "Trend Analysis";
            lineChart.Title.IsVisible = true;

            // Save the sample workbook
            wb.Save(filePath, SaveFormat.Xlsx);
        }
    }
}
