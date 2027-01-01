using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ApplyChartShadowEffect
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");

                string[] categories = { "Q1", "Q2", "Q3", "Q4" };
                double[] values = { 120.5, 150.0, 98.75, 180.25 };

                for (int i = 0; i < categories.Length; i++)
                {
                    worksheet.Cells[i + 1, 0].PutValue(categories[i]); // Column A
                    worksheet.Cells[i + 1, 1].PutValue(values[i]);   // Column B
                }

                // 3. Add a column chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B5", true);          // Values
                chart.NSeries.CategoryData = "A2:A5";      // Categories
                chart.Title.Text = "Quarterly Sales";

                // 4. Access the chart's shape object to apply a soft shadow
                ChartShape chartShape = chart.ChartObject;

                // Retrieve the ShadowEffect object (creates one if it does not exist)
                ShadowEffect shadow = chartShape.ShadowEffect;

                // 5. Configure custom shadow properties
                // a) Set a semi‑transparent dark gray color
                CellsColor shadowColor = workbook.CreateCellsColor();
                shadowColor.Color = Color.FromArgb(128, 0, 0, 0); // 50% transparent black
                shadow.Color = shadowColor;

                // b) Define offset (distance) and direction (angle)
                shadow.Distance = 12;   // offset distance in points
                shadow.Angle = 135;     // angle in degrees (135° points to bottom‑left)

                // c) Softness and blur
                shadow.Blur = 8;         // blur radius (0‑100 points)
                shadow.Size = 1.0;       // size multiplier (0‑2.0)

                // d) Transparency (0 = opaque, 1 = fully transparent)
                shadow.Transparency = 0.25; // 25% transparent

                // 6. Save the workbook to a file
                string outputPath = "ChartWithSoftShadow.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Shadow effect applied to the chart shape:");
                Console.WriteLine($"  Color (ARGB): {shadow.Color.Argb}");
                Console.WriteLine($"  Distance: {shadow.Distance} points");
                Console.WriteLine($"  Angle: {shadow.Angle}°");
                Console.WriteLine($"  Blur: {shadow.Blur} points");
                Console.WriteLine($"  Transparency: {shadow.Transparency}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while applying the shadow effect:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}