using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace TimelineExportDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for project phases
                // Columns: Phase | Start Date | End Date
                worksheet.Cells["A1"].PutValue("Phase");
                worksheet.Cells["B1"].PutValue("StartDate");
                worksheet.Cells["C1"].PutValue("EndDate");

                // Phase 1
                worksheet.Cells["A2"].PutValue("Planning");
                worksheet.Cells["B2"].PutValue(new DateTime(2023, 1, 1));
                worksheet.Cells["C2"].PutValue(new DateTime(2023, 2, 15));

                // Phase 2
                worksheet.Cells["A3"].PutValue("Design");
                worksheet.Cells["B3"].PutValue(new DateTime(2023, 2, 16));
                worksheet.Cells["C3"].PutValue(new DateTime(2023, 4, 30));

                // Phase 3
                worksheet.Cells["A4"].PutValue("Implementation");
                worksheet.Cells["B4"].PutValue(new DateTime(2023, 5, 1));
                worksheet.Cells["C4"].PutValue(new DateTime(2023, 9, 30));

                // Phase 4
                worksheet.Cells["A5"].PutValue("Testing");
                worksheet.Cells["B5"].PutValue(new DateTime(2023, 10, 1));
                worksheet.Cells["C5"].PutValue(new DateTime(2023, 11, 30));

                // Add a stacked bar chart to represent the timeline
                int chartIndex = worksheet.Charts.Add(ChartType.BarStacked, 7, 0, 25, 10);
                Chart timelineChart = worksheet.Charts[chartIndex];

                // Set the data range (including headers)
                timelineChart.SetChartDataRange("A1:C5", true);

                // Apply custom colors for each phase
                Color[] phaseColors = new Color[]
                {
                    Color.FromArgb(0x4F, 0x81, 0xBD), // Planning - blue
                    Color.FromArgb(0xC0, 0x50, 0x4D), // Design - red
                    Color.FromArgb(0x9B, 0xBA, 0x59), // Implementation - green
                    Color.FromArgb(0xFF, 0xC0, 0x00)  // Testing - orange
                };

                // Assign colors to each data point
                for (int i = 0; i < timelineChart.NSeries[0].Points.Count; i++)
                {
                    timelineChart.NSeries[0].Points[i].Area.ForegroundColor = phaseColors[i % phaseColors.Length];
                }

                // Optional: set chart title
                timelineChart.Title.Text = "Project Timeline";

                // Prepare high‑resolution image options (300 DPI JPEG)
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Jpeg,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    Quality = 100 // Max JPEG quality
                };

                // Export the chart to a high‑resolution JPEG file
                string outputImagePath = "ProjectTimeline_HighRes.jpg";
                timelineChart.ToImage(outputImagePath, imgOptions);
                Console.WriteLine($"Timeline chart exported successfully to '{outputImagePath}' with 300 DPI.");

                // Save the workbook for reference (optional)
                string workbookPath = "ProjectTimeline.xlsx";
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{workbookPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the timeline:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}