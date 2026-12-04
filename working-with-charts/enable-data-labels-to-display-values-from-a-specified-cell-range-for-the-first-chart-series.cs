// Title: How to use a worksheet cell range as custom data labels for the first series of a column chart in Aspose.Cells for C#
// Common Searches: Aspose.Cells C# set data labels from a cell range for the first series of a column chart | link custom text cells to chart data labels using Aspose.Cells API | display worksheet cell values as data labels in an Aspose.Cells column chart | configure DataLabels.LinkedSource and ShowCellRange properties in Aspose.Cells C# | customize font color and position of chart data labels in Aspose.Cells
// Tags: Aspose.Cells chart data labels linked to worksheet cells | column chart series label source range Aspose.Cells | DataLabels.ShowCellRange property Aspose.Cells C# | DataLabels.LinkedSource usage example | custom label font styling Aspose.Cells chart

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace AsposeCellsDataLabelsDemo
{
    // The example creates a workbook, fills columns with categories, values, and custom label text, adds a column chart, defines the series and categories, enables data labels for the first series, activates ShowCellRange, links the labels to the range C2:C4 via DataLabels.LinkedSource, applies font color, size, and position, and saves the workbook as DataLabelsFromCellRange.xlsx.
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
                //    Column A – Category names
                //    Column B – Numeric values for the chart
                //    Column C – Custom text that will be shown as data labels
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Alpha");
                sheet.Cells["A3"].PutValue("Beta");
                sheet.Cells["A4"].PutValue("Gamma");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["B4"].PutValue(150);

                sheet.Cells["C1"].PutValue("Label");
                sheet.Cells["C2"].PutValue("120 units");
                sheet.Cells["C3"].PutValue("85 units");
                sheet.Cells["C4"].PutValue("150 units");

                // 3. Add a column chart to the worksheet
                //    The chart will be placed from row 6, column 0 to row 22, column 10
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 22, 10);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Define the data series for the chart
                //    Values are taken from B2:B4, categories from A2:A4
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // 5. Enable data labels for the first series and link them to the custom range
                Series firstSeries = chart.NSeries[0];
                DataLabels dataLabels = firstSeries.DataLabels;

                // Show the numeric value (optional – you can hide it if you only want the linked text)
                dataLabels.ShowValue = true;

                // Enable the use of a cell range as the source for the data labels
                dataLabels.ShowCellRange = true;

                // Specify the cell range that contains the custom label text
                // The range must have the same number of cells as the series points
                dataLabels.LinkedSource = "C2:C4";

                // Optional styling for the data labels
                dataLabels.Font.Color = Color.DarkBlue;
                dataLabels.Font.Size = 10;
                dataLabels.Position = LabelPositionType.OutsideEnd;

                // 6. Save the workbook
                string outputPath = "DataLabelsFromCellRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be written to the console – no failures are hidden
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
