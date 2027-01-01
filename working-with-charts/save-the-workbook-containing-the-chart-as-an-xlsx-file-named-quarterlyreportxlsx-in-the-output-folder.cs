using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts; // Required for Chart and ChartType

namespace QuarterlyReportGenerator
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define the output directory and file name
            string outputDirectory = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output");
            string outputFile = Path.Combine(outputDirectory, "QuarterlyReport.xlsx");

            try
            {
                // Ensure the output directory exists
                if (!Directory.Exists(outputDirectory))
                {
                    Directory.CreateDirectory(outputDirectory);
                }

                // Create a new workbook (default format is Xlsx)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Quarterly Data";

                // Populate sample data for the chart
                // Header row
                sheet.Cells["A1"].PutValue("Quarter");
                sheet.Cells["B1"].PutValue("Revenue");

                // Sample quarterly data
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["B2"].PutValue(15000);
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["B3"].PutValue(21000);
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["B4"].PutValue(18000);
                sheet.Cells["A5"].PutValue("Q4");
                sheet.Cells["B5"].PutValue(24000);

                // Add a column chart to visualize the data
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Quarterly Revenue";
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Save the workbook as an XLSX file
                workbook.Save(outputFile, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while generating the quarterly report:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}