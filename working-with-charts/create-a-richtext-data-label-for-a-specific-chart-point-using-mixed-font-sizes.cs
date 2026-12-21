// Title: How to create a rich‑text data label with mixed font sizes for a single chart point using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set different font sizes within a chart data label | Create custom rich text label for a specific point in a column chart using Aspose.Cells | Change font color and size of part of a chart point label in .NET | Aspose.Cells chart point data label mixed fonts example | Set outside end position for a data label on a chart point with Aspose.Cells
// Tags: rich text chart data label Aspose.Cells | mixed font sizes label column chart .NET | custom label text specific chart point Aspose.Cells | Characters method font formatting Aspose.Cells | outside end label position Aspose.Cells chart

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RichTextDataLabelDemo
{
    // The example demonstrates creating a workbook, adding a column chart, enabling a data label for the first point, assigning a custom label text (e.g., "Alpha: 120"), and using the Characters method to apply a 12‑pt dark blue font to the category part and a 20‑pt dark red font to the value part. It also shows positioning the label outside the end of the point and saving the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                // Header
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Data rows
                sheet.Cells["A2"].PutValue("Alpha");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Beta");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Gamma");
                sheet.Cells["B4"].PutValue(150);

                // 3. Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 15);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories

                // 5. Access the first series and its first point
                Series series = chart.NSeries[0];
                ChartPoint firstPoint = series.Points[0]; // Corresponds to "Alpha" value

                // 6. Enable data label for this specific point
                firstPoint.DataLabels.ShowValue = true;   // Show the numeric value
                firstPoint.DataLabels.ShowCategoryName = true; // Show the category name

                // 7. Build a custom label text: "Alpha: 120"
                // By default, ShowCategoryName + ShowValue will produce "Alpha 120"
                // We'll replace the space with a colon and format parts separately.
                // First, get the current text
                string originalText = firstPoint.DataLabels.Text; // Might be empty initially
                // Construct our desired text
                string customText = "Alpha: 120";
                firstPoint.DataLabels.Text = customText;

                // 8. Apply mixed font sizes:
                //    - "Alpha:" (first 6 characters) -> size 12
                //    - "120"   (last 3 characters) -> size 20
                // Characters method returns a FontSetting object for the range.
                // Note: Characters(startIndex, length) uses zero‑based indexing.
                FontSetting categoryPart = firstPoint.DataLabels.Characters(0, 6);
                categoryPart.Font.Size = 12;
                categoryPart.Font.Color = Color.DarkBlue;
                categoryPart.Font.IsBold = true;

                FontSetting valuePart = firstPoint.DataLabels.Characters(7, 3);
                valuePart.Font.Size = 20;
                valuePart.Font.Color = Color.DarkRed;
                valuePart.Font.IsBold = true;

                // 9. Optionally, adjust label position
                firstPoint.DataLabels.Position = LabelPositionType.OutsideEnd;

                // 10. Save the workbook
                string outputPath = "RichTextDataLabel.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the rich‑text data label:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
