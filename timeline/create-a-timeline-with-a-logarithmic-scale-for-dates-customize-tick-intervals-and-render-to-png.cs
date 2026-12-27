using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace TimelineLogScaleDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPng = "TimelineLogScale.png";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate it with sample date data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header
                cells["A1"].PutValue("Date");
                cells["B1"].PutValue("Value");

                // Sample dates (spanning several months) and random values
                DateTime startDate = new DateTime(2023, 1, 1);
                Random rnd = new Random();

                for (int i = 0; i < 30; i++)
                {
                    // Increment date by 4 days each row
                    DateTime curDate = startDate.AddDays(i * 4);
                    Cell dateCell = cells[i + 1, 0];
                    dateCell.PutValue(curDate);

                    // Apply a built‑in date number format (Excel serial number)
                    Style style = dateCell.GetStyle();
                    style.Number = 14; // Built‑in date format
                    dateCell.SetStyle(style);

                    cells[i + 1, 1].PutValue(rnd.Next(10, 100));
                }

                // ------------------------------------------------------------
                // 2. Add a line chart that will act as our "timeline"
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Line, 5, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Logarithmic Date Timeline";

                // Set the data source for the series
                chart.NSeries.Add("B2:B31", true);
                chart.NSeries.CategoryData = "A2:A31";

                // ------------------------------------------------------------
                // 3. Configure the category (date) axis for logarithmic scaling
                // ------------------------------------------------------------
                Axis categoryAxis = chart.CategoryAxis;
                categoryAxis.IsLogarithmic = true;          // Enable logarithmic scale
                categoryAxis.LogBase = 10;                  // Log base (optional)

                // Major unit on a log scale corresponds to one log step (10^1 = 10 days)
                categoryAxis.MajorUnit = 1;

                // Show minor ticks
                categoryAxis.MinorTickMark = TickMarkType.Inside;

                // Note: Minimum, Maximum and NumberFormat are not supported for CategoryAxis
                // in the current Aspose.Cells version, so they are omitted.

                // ------------------------------------------------------------
                // 4. Render the chart to a PNG image
                // ------------------------------------------------------------
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPng));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the chart directly to a PNG file
                chart.ToImage(outputPng);

                Console.WriteLine($"Timeline chart with logarithmic date axis saved to \"{outputPng}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}