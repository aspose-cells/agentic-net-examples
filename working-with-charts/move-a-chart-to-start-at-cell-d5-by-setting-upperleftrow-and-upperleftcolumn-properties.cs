// Title: Moving an Aspose.Cells chart to start at cell D5 by setting UpperLeftRow and UpperLeftColumn in C#
// Common Searches: Aspose.Cells C# set UpperLeftRow to position chart at D5 | How to move an Aspose.Cells chart to a specific worksheet cell in .NET | Programmatically change chart location with Aspose.Cells API | Set chart upper‑left corner to cell D5 using Aspose.Cells | Adjust Aspose.Cells chart object coordinates in C#
// Tags: Aspose.Cells chart UpperLeftRow property C# | Aspose.Cells chart UpperLeftColumn property C# | Aspose.Cells set chart location programmatically | Aspose.Cells move chart to specific cell | Aspose.Cells chart object coordinates .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartPositionExample
{
    // The example creates a workbook, adds sample data, inserts a column chart, and then repositions the chart so its upper‑left corner aligns with cell D5 by assigning UpperLeftRow = 4 and UpperLeftColumn = 3 before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["A3"].PutValue("Banana");
                worksheet.Cells["A4"].PutValue("Cherry");

                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["B2"].PutValue(30);
                worksheet.Cells["B3"].PutValue(45);
                worksheet.Cells["B4"].PutValue(25);

                // Add a column chart with an initial position (rows 5-15, columns 0-5)
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Move the chart so that its upper‑left corner starts at cell D5
                // Cell D5 => zero‑based row index 4, column index 3
                chart.ChartObject.UpperLeftRow = 4;      // Row 5 (zero‑based)
                chart.ChartObject.UpperLeftColumn = 3;   // Column D (zero‑based)

                // Optionally, adjust the lower‑right corner to control size
                // Here we keep the original size by not changing LowerRightRow/Column

                // Save the workbook
                string outputPath = "ChartMovedToD5.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Chart successfully positioned at D5 and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
