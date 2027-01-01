// Title: Add a line series to the secondary vertical axis in an Aspose.Cells chart using C#
// Common Searches: Aspose.Cells C# plot line series on secondary vertical axis | how to assign a chart series to second axis with Aspose.Cells .NET | create dual‑axis line chart using Aspose.Cells for .NET | C# Aspose.Cells secondary axis example for line chart | set PlotOnSecondAxis property in Aspose.Cells chart series
// Tags: Aspose.Cells secondary axis line chart | C# PlotOnSecondAxis property usage | dual axis chart generation Aspose.Cells | line chart with primary and secondary data Aspose.Cells | save chart as XLSX using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsSecondaryAxisDemo
{
    // The sample creates a workbook, fills it with sample data, adds a line chart, defines a primary series from column B and a secondary series from column C, assigns the secondary series to the secondary vertical axis by setting PlotOnSecondAxis = true, adds a chart title, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Primary");
                sheet.Cells["C1"].PutValue("Secondary");

                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");

                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["B3"].PutValue(40);
                sheet.Cells["B4"].PutValue(35);
                sheet.Cells["B5"].PutValue(50);

                sheet.Cells["C2"].PutValue(200);
                sheet.Cells["C3"].PutValue(180);
                sheet.Cells["C4"].PutValue(220);
                sheet.Cells["C5"].PutValue(210);

                // Add a line chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Line, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Primary series data range
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Secondary series data range
                chart.NSeries.Add("C2:C5", true);
                Series secondarySeries = chart.NSeries[1];

                // Assign the series to the secondary vertical axis
                secondarySeries.PlotOnSecondAxis = true;

                // Optional: give the chart a title
                chart.Title.Text = "Primary vs Secondary Axis Example";

                // Save the workbook
                string outputPath = "SecondaryAxisChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
