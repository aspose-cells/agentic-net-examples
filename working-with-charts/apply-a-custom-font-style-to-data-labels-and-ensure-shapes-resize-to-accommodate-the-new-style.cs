// Title: Style chart data labels with a custom font and auto‑resize their shapes using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set custom font for chart data labels and resize shape | enable IsResizeShapeToFitText for Excel chart labels with Aspose.Cells | apply bold Calibri font to column chart data labels in Aspose.Cells .NET | disable AutoScaleFont for chart data labels using Aspose.Cells example | C# tutorial for formatting chart data labels in Aspose.Cells
// Tags: chart data label custom font Aspose.Cells | IsResizeShapeToFitText property chart labels | disable AutoScaleFont for Excel chart labels | column chart data label styling C# | Aspose.Cells chart label shape resizing

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace AsposeCellsDataLabelStyling
{
    // The example creates a workbook, adds sample data, inserts a column chart, shows data label values, applies a Calibri 12 pt dark‑blue bold font with single underline, enables the label shape to auto‑resize to fit the styled text, disables automatic font scaling, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate sample data for the chart
                // -----------------------------------------------------------------
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["A2"].PutValue("Alpha");
                worksheet.Cells["B2"].PutValue(30);
                worksheet.Cells["A3"].PutValue("Beta");
                worksheet.Cells["B3"].PutValue(55);
                worksheet.Cells["A4"].PutValue("Gamma");
                worksheet.Cells["B4"].PutValue(80);

                // -----------------------------------------------------------------
                // 3. Add a column chart to the worksheet
                // -----------------------------------------------------------------
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data range for the series
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // -----------------------------------------------------------------
                // 4. Access the DataLabels of the first series
                // -----------------------------------------------------------------
                DataLabels dataLabels = chart.NSeries[0].DataLabels;

                // Show the values on the data labels
                dataLabels.ShowValue = true;

                // -----------------------------------------------------------------
                // 5. Apply a custom font style to the data labels
                // -----------------------------------------------------------------
                // Font name, size, color, bold, italic, underline
                dataLabels.Font.Name = "Calibri";
                dataLabels.Font.Size = 12;
                dataLabels.Font.Color = Color.DarkBlue;
                dataLabels.Font.IsBold = true;
                dataLabels.Font.IsItalic = false;
                dataLabels.Font.Underline = FontUnderlineType.Single;

                // -----------------------------------------------------------------
                // 6. Ensure the shape containing the data label resizes to fit the new style
                // -----------------------------------------------------------------
                // The DataLabels class inherits from ChartTextFrame, which provides
                // the IsResizeShapeToFitText property.
                dataLabels.IsResizeShapeToFitText = true;

                // Optionally, turn off automatic font scaling so the shape size drives the text size
                dataLabels.AutoScaleFont = false;

                // -----------------------------------------------------------------
                // 7. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "ChartWithStyledDataLabels.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors – do not hide failures
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
