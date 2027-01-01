// Title: Create a combo Area and Line chart in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create combo chart with area and line series | generate Excel chart showing trend as area and volume as line using Aspose.Cells | how to set different series types in the same Aspose.Cells chart C# | add area series for trend data and line series for volume data in Aspose.Cells | Aspose.Cells chart legend position bottom example C#
// Tags: Aspose.Cells combo chart series types | C# area series for trend data Aspose.Cells | C# line series for volume data Aspose.Cells | Aspose.Cells chart legend bottom placement | populate worksheet sample data Aspose.Cells C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ComboAreaLineChartExample
{
    // The example creates a new workbook, fills it with dates, trend values, and volume numbers, then adds a combo chart where the trend column is displayed as an Area series and the volume column as a Line series. It sets a chart title, positions the legend at the bottom, and saves the workbook as ComboAreaLineChart.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data: Date, Trend (e.g., price), Volume
                // Header row
                cells["A1"].PutValue("Date");
                cells["B1"].PutValue("Trend");
                cells["C1"].PutValue("Volume");

                // Sample data rows
                DateTime startDate = new DateTime(2023, 1, 1);
                Random rnd = new Random();
                for (int i = 0; i < 10; i++)
                {
                    // Date column
                    cells[i + 1, 0].PutValue(startDate.AddDays(i));
                    // Trend column (simulated price)
                    cells[i + 1, 1].PutValue(50 + rnd.NextDouble() * 10);
                    // Volume column (simulated volume)
                    cells[i + 1, 2].PutValue(1000 + rnd.Next(0, 500));
                }

                // Add a combo chart (Area + Line) to the worksheet
                // Define the chart's position (rows 12-26, columns 0-7)
                int chartIndex = sheet.Charts.Add(ChartType.Area, 12, 0, 26, 7);
                Chart chart = sheet.Charts[chartIndex];

                // Set chart title
                chart.Title.Text = "Trend (Area) and Volume (Line)";

                // Add the Area series for the Trend data (B2:B11)
                chart.NSeries.Add("B2:B11", true);
                chart.NSeries[0].Type = ChartType.Area; // Ensure Area type

                // Add the Line series for the Volume data (C2:C11)
                chart.NSeries.Add("C2:C11", true);
                chart.NSeries[1].Type = ChartType.Line; // Change to Line type

                // Optional: set legend position
                chart.Legend.Position = LegendPositionType.Bottom;

                // Save the workbook to a file
                string outputPath = "ComboAreaLineChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the combo chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
