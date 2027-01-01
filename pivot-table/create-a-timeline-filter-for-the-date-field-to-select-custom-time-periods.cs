// Title: How to apply a custom date range filter to a PivotTable timeline using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set custom start and end dates on a pivot table timeline | filter pivot table data by specific date range using Aspose.Cells Timeline.Select | apply February to March date filter to an Excel timeline with Aspose.Cells .NET | Aspose.Cells timeline filter example for a custom period in C# | create and position a timeline control for a pivot table in Aspose.Cells
// Tags: Aspose.Cells timeline custom date range | C# pivot table timeline API | Aspose.Cells timeline.Select usage | Excel timeline shape positioning Aspose.Cells | Aspose.Cells filter pivot data by date

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Timelines;

namespace TimelineFilterDemo
{
    // The sample creates an Excel workbook, adds ship dates and sales, builds a pivot table, inserts a timeline linked to the Ship Date field, positions the timeline shape, and then uses Timeline.Select to filter the data to the period from February 1, 2023 to March 31, 2023 before saving the file.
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

                // Header row
                sheet.Cells["A1"].PutValue("Ship Date");
                sheet.Cells["B1"].PutValue("Sales");

                // Sample data
                DateTime[] dates = new DateTime[]
                {
                    new DateTime(2023, 1, 5),
                    new DateTime(2023, 1, 12),
                    new DateTime(2023, 2, 3),
                    new DateTime(2023, 2, 20),
                    new DateTime(2023, 3, 8),
                    new DateTime(2023, 3, 25),
                    new DateTime(2023, 4, 10),
                    new DateTime(2023, 4, 18)
                };
                double[] sales = new double[] { 1500, 2300, 1800, 2100, 2500, 1900, 3000, 2700 };

                for (int i = 0; i < dates.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(dates[i]); // Column A
                    sheet.Cells[i + 2, 1].PutValue(sales[i]); // Column B
                }

                // Create a pivot table (destination cell D3 -> row 2, column 3)
                PivotTableCreateOptions ptOptions = new PivotTableCreateOptions
                {
                    IsXlsClassic = true // preserve classic behavior
                };
                // Add returns a PivotTable object in recent API versions
                PivotTable pivotTable = sheet.PivotTables.Add("=Data!$A$1:$B$9", 2, 3, ptOptions);

                // Configure pivot fields
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Ship Date");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Refresh pivot cache and calculate data
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // Add a timeline linked to the pivot table
                int timelineIndex = sheet.Timelines.Add(pivotTable, 0, 0, "Ship Date");
                Timeline timeline = sheet.Timelines[timelineIndex];

                // Position the timeline using the Shape object (recommended)
                timeline.Shape.Left = 500;
                timeline.Shape.Top = 50;

                // Apply a custom time period filter
                DateTime customStart = new DateTime(2023, 2, 1);
                DateTime customEnd = new DateTime(2023, 3, 31);
                // Set the desired level (optional). If unavailable, this line can be omitted.
                // timeline.CurrentLevel = TimelineLevelType.Days;
                timeline.Select(customStart, customEnd, true); // apply filter

                // Save the workbook
                string outputPath = "TimelineCustomFilterDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine($"Timeline custom filter applied: {customStart:d} – {customEnd:d}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
