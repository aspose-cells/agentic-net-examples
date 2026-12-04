// Title: Resize Excel chart data label shapes to fit bold text with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# resize chart data label shape after applying bold font | How to prevent data label overflow in an Excel column chart using Aspose.Cells | Set IsResizeShapeToFitText and AutoScaleFont for each chart point in Aspose.Cells .NET | Make chart data labels auto‑adjust size when using bold font in Aspose.Cells | Resize data label shapes for bold text in Excel charts with Aspose.Cells API
// Tags: Aspose.Cells chart data label auto resize | IsResizeShapeToFitText property Aspose.Cells | auto scale font chart data labels .NET | bold font overflow prevention Excel chart Aspose | column chart data label shape resizing C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace ResizeDataLabelShapes
{
    // The example creates a workbook, adds a column chart, shows values in data labels, applies a bold 12‑point font, and iterates over each chart point to enable IsResizeShapeToFitText and AutoScaleFont, ensuring the data label shapes automatically expand to accommodate the bold text before saving the file as XLSX.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output file
            const string outputPath = "ChartDataLabelsBoldResized.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                // Header
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");

                // Data rows
                worksheet.Cells["A2"].PutValue("Alpha");
                worksheet.Cells["A3"].PutValue("Beta");
                worksheet.Cells["A4"].PutValue("Gamma");
                worksheet.Cells["B2"].PutValue(15);
                worksheet.Cells["B3"].PutValue(30);
                worksheet.Cells["B4"].PutValue(45);

                // 3. Add a column chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories

                // 4. Access the first series' data labels
                DataLabels seriesDataLabels = chart.NSeries[0].DataLabels;

                // Show the value in each data label
                seriesDataLabels.ShowValue = true;

                // Apply bold font to the data labels (this may cause overflow)
                seriesDataLabels.Font.IsBold = true;
                seriesDataLabels.Font.Size = 12; // optional: increase size for visibility
                seriesDataLabels.Font.Color = Color.Black;

                // 5. Ensure each individual point's data label shape resizes to fit the bold text
                // The DataLabels object itself controls the default for all points,
                // but we also iterate over points to guarantee the setting.
                foreach (ChartPoint point in chart.NSeries[0].Points)
                {
                    // Enable auto‑resize of the shape to fit the text
                    point.DataLabels.IsResizeShapeToFitText = true;

                    // Optionally enable auto‑scaling of the font when the shape size changes
                    point.DataLabels.AutoScaleFont = true;

                    // Keep the bold setting for each point (in case point overrides series settings)
                    point.DataLabels.Font.IsBold = true;
                }

                // 6. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Data labels are bold and their shapes have been resized to fit the text.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
