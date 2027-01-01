using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace TimelineToPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate sample data: dates (weekly) in column A and values in column B.
                // -----------------------------------------------------------------
                DateTime startDate = new DateTime(2023, 1, 1);
                for (int i = 0; i < 8; i++)
                {
                    DateTime currentDate = startDate.AddDays(i * 7);
                    sheet.Cells[i + 1, 0].PutValue(currentDate);
                    sheet.Cells[i + 1, 1].PutValue(10 + i * 5);
                }

                // Add headers
                sheet.Cells[0, 0].PutValue("Date");
                sheet.Cells[0, 1].PutValue("Value");

                // -----------------------------------------------------------------
                // 3. Create a line chart that will act as the timeline.
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Line, 10, 0, 30, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart (including headers)
                chart.SetChartDataRange("A1:B9", true);

                // -----------------------------------------------------------------
                // 4. Configure the category (date) axis to display weekly intervals.
                // -----------------------------------------------------------------
                Axis categoryAxis = chart.CategoryAxis;
                // Use time scale for date axis
                categoryAxis.CategoryType = CategoryType.TimeScale;
                // Set major unit to 7 days (weekly) and specify the scale as days
                categoryAxis.MajorUnit = 7;
                categoryAxis.MajorUnitScale = TimeUnit.Days;
                // Minor unit can remain default or set to 1 day
                categoryAxis.MinorUnit = 1;
                categoryAxis.MinorUnitScale = TimeUnit.Days;

                // -----------------------------------------------------------------
                // 5. Apply bold formatting to chart title.
                // -----------------------------------------------------------------
                chart.Title.Text = "Weekly Timeline";
                chart.Title.Font.IsBold = true;

                // -----------------------------------------------------------------
                // 6. Save the workbook as a PDF document.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                string outputPath = "TimelineWeekly.pdf";

                // Ensure the output directory exists (if a directory is specified)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF successfully created at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the timeline PDF:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}