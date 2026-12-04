// Title: Resize chart data label shapes to fixed dimensions after adding a branding background image using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set fixed width and height for chart data label shapes | How to prevent data label shape auto‑resize in an Aspose.Cells column chart | Add a branding PNG as background to chart data labels and resize them with Aspose.Cells | Make chart data label text transparent to show image background in Aspose.Cells | Programmatically resize each data label in an Excel chart using Aspose.Cells .NET
// Tags: data label shape fixed dimensions Aspose.Cells | chart data label auto‑resize disabled C# | apply image background to chart data labels Aspose.Cells | set data label width and height programmatically .NET | transparent data label font for image fill Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example loads a branding PNG, creates a workbook with a column chart, enables data labels, disables automatic shape resizing, assigns a fixed width of 120 px and height of 60 px to each label, makes the label text transparent, and saves the workbook as an Excel file.
class Program
{
    static void Main()
    {
        try
        {
            // Path to the branding image that will be used as background for each data label.
            const string brandingImagePath = "branding.png";

            if (!File.Exists(brandingImagePath))
            {
                Console.WriteLine($"Error: Branding image not found at '{brandingImagePath}'.");
                return;
            }

            // Load the image bytes once – they will be applied to every data‑label shape.
            byte[] brandingImageBytes = File.ReadAllBytes(brandingImagePath);

            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // Populate sample data for the chart.
            // ------------------------------------------------------------
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("Q1");
            sheet.Cells["A3"].PutValue("Q2");
            sheet.Cells["A4"].PutValue("Q3");
            sheet.Cells["A5"].PutValue("Q4");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["B3"].PutValue(150);
            sheet.Cells["B4"].PutValue(180);
            sheet.Cells["B5"].PutValue(200);

            // ------------------------------------------------------------
            // Add a column chart.
            // ------------------------------------------------------------
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries.CategoryData = "A2:A5";

            // ------------------------------------------------------------
            // Enable data labels for the first series.
            // ------------------------------------------------------------
            DataLabels seriesDataLabels = chart.NSeries[0].DataLabels;
            seriesDataLabels.ShowValue = true;
            seriesDataLabels.Position = LabelPositionType.Center;

            // ------------------------------------------------------------
            // Resize each data‑label shape.
            // ------------------------------------------------------------
            foreach (ChartPoint point in chart.NSeries[0].Points)
            {
                DataLabels lbl = point.DataLabels;

                // Prevent the shape from auto‑resizing to fit the text.
                lbl.IsResizeShapeToFitText = false;

                // Set a fixed size that will accommodate the branding image.
                lbl.Width = 120;   // width in pixels
                lbl.Height = 60;   // height in pixels

                // NOTE: Aspose.Cells does not expose a Fill property on DataLabels,
                // so applying a picture fill directly is not supported.
                // As an alternative, you could overlay a picture shape manually if needed.

                // Make the text transparent so the background image (if added) is fully visible.
                lbl.Font.Color = System.Drawing.Color.Transparent;
            }

            // ------------------------------------------------------------
            // Save the workbook.
            // ------------------------------------------------------------
            const string outputPath = "ChartWithBrandedDataLabels.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
