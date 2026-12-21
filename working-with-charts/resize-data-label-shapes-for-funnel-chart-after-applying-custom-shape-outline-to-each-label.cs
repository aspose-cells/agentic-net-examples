// Title: Resizing and styling data label shapes in a funnel chart using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set fixed width and height for funnel chart data label shapes | disable automatic resizing of data label shapes in an Aspose.Cells funnel chart | apply custom border and transparent background to funnel chart data labels with Aspose.Cells | change font style of funnel chart data labels in Aspose.Cells .NET | iterate over chart points to format data labels in Aspose.Cells C#
// Tags: funnel chart data label shape resizing Aspose.Cells | custom border for chart data labels C# | fixed label shape dimensions Aspose.Cells | disable auto resize of data label shape Aspose.Cells | transparent background for chart data labels Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The example creates a workbook, adds category and value data, inserts a funnel chart, enables data labels, and then loops through each chart point to turn off automatic shape resizing, assign a fixed width of 100 points and height of 30 points to the label shapes, apply a visible dark‑blue border, set a transparent background, and customize the font before saving the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // 2. Populate sample data for a funnel chart
            //    Column A – Category names
            //    Column B – Corresponding values
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");

            string[] categories = { "Prospects", "Qualified Leads", "Proposals", "Negotiations", "Closed Deals" };
            double[] values = { 5000, 3500, 2000, 1200, 800 };

            for (int i = 0; i < categories.Length; i++)
            {
                sheet.Cells[i + 2, 0].PutValue(categories[i]);   // A column
                sheet.Cells[i + 2, 1].PutValue(values[i]);      // B column
            }

            // 3. Add a Funnel chart
            int chartIndex = sheet.Charts.Add(ChartType.Funnel, 5, 0, 25, 10);
            Chart funnelChart = sheet.Charts[chartIndex];

            // 4. Set the data source for the chart
            funnelChart.NSeries.Add("B2:B6", true);          // Values
            funnelChart.NSeries.CategoryData = "A2:A6";      // Categories

            // 5. Enable data labels for the series
            DataLabels seriesLabels = funnelChart.NSeries[0].DataLabels;
            seriesLabels.ShowValue = true;                  // Show the numeric value
            seriesLabels.Position = LabelPositionType.Center; // Position inside the funnel segment

            // 6. Apply a custom outline to each data label shape and resize the shape
            //    Iterate over each point because each point has its own DataLabels object.
            foreach (ChartPoint point in funnelChart.NSeries[0].Points)
            {
                // Disable automatic resizing to fit the text
                point.DataLabels.IsResizeShapeToFitText = false;

                // Set a fixed size for the label shape (width & height in points)
                point.DataLabels.Width = 100;   // Approx. 100 points (~1.4 inches)
                point.DataLabels.Height = 30;   // Approx. 30 points (~0.4 inches)

                // Apply a custom outline (border) to the label shape
                point.DataLabels.Border.IsVisible = true;
                point.DataLabels.Border.Color = Color.DarkBlue;
                point.DataLabels.Border.Weight = WeightType.SingleLine; // Thin border

                // Optional: make the label background semi‑transparent
                point.DataLabels.BackgroundMode = BackgroundMode.Transparent;

                // Optional: adjust font to make the label readable inside the fixed shape
                point.DataLabels.Font.Size = 10;
                point.DataLabels.Font.Color = Color.White;
                point.DataLabels.Font.IsBold = true;
            }

            // 7. Save the workbook
            string outFile = "FunnelChart_DataLabels_Resized.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
