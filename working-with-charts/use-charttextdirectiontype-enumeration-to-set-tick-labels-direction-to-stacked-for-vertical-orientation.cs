// Title: Set category axis tick labels to stacked (vertical) orientation with ChartTextDirectionType in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set category axis tick labels stacked | How to make chart tick labels vertical using ChartTextDirectionType in .NET | Stacked text direction for X‑axis labels in Aspose.Cells column chart | Change tick label orientation to stacked in an Aspose.Cells workbook | C# example for vertical tick labels on chart axis with Aspose.Cells
// Tags: ChartTextDirectionType stacked orientation | category axis tick label direction Aspose.Cells | vertical tick labels column chart .NET | Aspose.Cells chart label formatting example | save workbook as xlsx and pdf Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace AsposeCellsTickLabelsStackedDirection
{
    // The example creates a workbook, adds a column chart with sample data, and sets the category axis tick labels to the Stacked direction (vertical orientation) using ChartTextDirectionType.Stacked. It also demonstrates adjusting the label offset and saving the workbook as both XLSX and PDF.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["A2"].PutValue("Alpha");
                worksheet.Cells["A3"].PutValue("Beta");
                worksheet.Cells["A4"].PutValue("Gamma");

                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["B2"].PutValue(15);
                worksheet.Cells["B3"].PutValue(30);
                worksheet.Cells["B4"].PutValue(45);

                // Add a column chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";     // Categories

                // Set a title for the chart (optional)
                chart.Title.Text = "Sample Column Chart";
                chart.Title.Font.Color = Color.Blue;
                chart.Title.Font.Size = 12;

                // ------------------------------------------------------------
                // Set tick labels direction to Stacked (vertical orientation)
                // ------------------------------------------------------------
                // The TickLabels object belongs to the Category (X) axis.
                // By assigning ChartTextDirectionType.Stacked we stack the characters
                // vertically, which is useful for narrow category labels.
                chart.CategoryAxis.TickLabels.DirectionType = ChartTextDirectionType.Stacked;

                // Optionally, you can also adjust the offset to improve readability
                chart.CategoryAxis.TickLabels.Offset = 50; // distance from the axis

                // Save the workbook in XLSX format
                string outputXlsx = "TickLabelsStackedDirection.xlsx";
                workbook.Save(outputXlsx, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as '{outputXlsx}'.");

                // Save the same workbook as PDF to demonstrate rendering
                string outputPdf = "TickLabelsStackedDirection.pdf";
                workbook.Save(outputPdf, SaveFormat.Pdf);
                Console.WriteLine($"Workbook also saved as '{outputPdf}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
