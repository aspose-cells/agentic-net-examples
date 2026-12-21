// Title: Create a scatter chart with data labels linked to worksheet cells using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add data labels to scatter chart from a cell range | link scatter chart point labels to notes column using Aspose.Cells | show custom text for each point in an Aspose.Cells scatter series | set data label source to worksheet cells in Aspose.Cells scatter plot | position scatter chart data labels above points with Aspose.Cells .NET
// Tags: scatter chart data labels linked to cells Aspose.Cells | Aspose.Cells DataLabels ShowCellRange property | link chart labels to worksheet range C# | Aspose.Cells scatter series label positioning | export scatter chart with custom notes to XLSX

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ScatterChartDataLabelsLink
{
    // The example creates a new workbook, fills columns A, B, and C with X values, Y values, and descriptive notes, adds a scatter chart, assigns X and Y ranges, enables data labels, links each label to the corresponding note in column C using the ShowCellRange and LinkedSource properties, positions the labels above the points, and saves the workbook as ScatterChartWithLinkedLabels.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data
                // Column A – X values
                // Column B – Y values
                // Column C – Descriptive notes for each point
                sheet.Cells["A1"].PutValue("X");
                sheet.Cells["B1"].PutValue("Y");
                sheet.Cells["C1"].PutValue("Note");

                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["C2"].PutValue("First point");

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["C3"].PutValue("Second point");

                sheet.Cells["A4"].PutValue(3);
                sheet.Cells["B4"].PutValue(15);
                sheet.Cells["C4"].PutValue("Third point");

                sheet.Cells["A5"].PutValue(4);
                sheet.Cells["B5"].PutValue(25);
                sheet.Cells["C5"].PutValue("Fourth point");

                // 3. Add a scatter chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Scatter, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the series
                // Y values are taken from column B, X values from column A
                chart.NSeries.Add("B2:B5", true);          // Y values
                chart.NSeries[0].XValues = "A2:A5";       // X values

                // 5. Enable data labels and link each label to the corresponding note in column C
                Series series = chart.NSeries[0];
                series.DataLabels.ShowValue = false;               // We don't want the numeric value
                series.DataLabels.ShowCategoryName = false;        // Not needed for scatter
                series.DataLabels.ShowCellRange = true;            // Enable linking to a cell range
                series.DataLabels.LinkedSource = "C2:C5";          // Range containing the notes
                series.DataLabels.Position = LabelPositionType.Above; // Optional: place label above the point

                // 6. Save the workbook
                string outputPath = "ScatterChartWithLinkedLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
