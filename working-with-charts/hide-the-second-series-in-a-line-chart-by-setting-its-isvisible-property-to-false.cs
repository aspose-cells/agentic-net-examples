// Title: Hide the second data series in an Aspose.Cells line chart using C#
// Common Searches: Aspose.Cells C# hide second series in line chart | remove a data series from an Excel line chart with Aspose.Cells | set chart series IsVisible false using Aspose.Cells .NET | exclude a series from a line chart without deleting data in Aspose.Cells | how to hide a series in an Aspose.Cells generated Excel chart
// Tags: hide chart series Aspose.Cells C# | remove series from line chart Aspose.Cells | chart series visibility control Aspose.Cells | Aspose.Cells line chart series manipulation | Excel chart series management Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace HideSecondSeriesDemo
{
    // Demonstrates creating a workbook with two data series, adding a line chart, and hiding the second series by removing it from the chart's NSeries collection, then saving the file as XLSX using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data for two series.
                // Category (X) values.
                cells["A1"].PutValue("Category");
                cells["A2"].PutValue("Jan");
                cells["A3"].PutValue("Feb");
                cells["A4"].PutValue("Mar");
                cells["A5"].PutValue("Apr");

                // First series values.
                cells["B1"].PutValue("Series 1");
                cells["B2"].PutValue(10);
                cells["B3"].PutValue(20);
                cells["B4"].PutValue(30);
                cells["B5"].PutValue(40);

                // Second series values.
                cells["C1"].PutValue("Series 2");
                cells["C2"].PutValue(15);
                cells["C3"].PutValue(25);
                cells["C4"].PutValue(35);
                cells["C5"].PutValue(45);

                // Add a line chart to the worksheet.
                int chartIndex = sheet.Charts.Add(ChartType.Line, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Add both series to the chart.
                // The range "B2:C5" contains the values for the two series.
                // The first column (A) provides the category (X) axis data.
                chart.NSeries.Add("B2:C5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Optionally set series names (taken from the header cells).
                chart.NSeries[0].Name = "Series 1";
                chart.NSeries[1].Name = "Series 2";

                // Hide the second series by removing it from the series collection.
                // This effectively makes the second series not appear in the chart.
                if (chart.NSeries.Count > 1)
                {
                    chart.NSeries.RemoveAt(1);
                }

                // Save the workbook.
                string outputPath = "HideSecondSeriesDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'. The second series is hidden in the chart.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
