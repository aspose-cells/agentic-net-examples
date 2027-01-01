// Title: Verify custom pie chart slice colors against expected RGB values using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# verify pie chart slice RGB colors | compare ChartPoint.Area.ForegroundColor with expected color in .NET | how to test custom slice colors in an Excel pie chart using Aspose.Cells | programmatically check pie chart slice colors in C# workbook | validate Excel chart point colors against predefined RGB values Aspose
// Tags: pie chart slice color verification Aspose.Cells | ChartPoint area foreground color comparison C# | custom RGB colors for Excel pie chart .NET | Aspose.Cells chart point color validation | verify chart slice colors programmatically

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates an Excel workbook with a pie chart, assigns specific RGB colors to each slice via ChartPoint.Area.ForegroundColor, forces chart calculation, then iterates through the chart points comparing the actual ForegroundColor to the predefined expected colors, outputs verification results, and saves the workbook for visual inspection.
class Program
{
    static void Main()
    {
        // Path to the output file (adjust as needed)
        const string outputPath = "SliceColorVerification.xlsx";

        // 1. Create a new workbook and obtain the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // 2. Populate sample data for a pie chart
        // Categories
        sheet.Cells["A1"].PutValue("Category");
        sheet.Cells["A2"].PutValue("Apple");
        sheet.Cells["A3"].PutValue("Banana");
        sheet.Cells["A4"].PutValue("Cherry");
        // Values
        sheet.Cells["B1"].PutValue("Value");
        sheet.Cells["B2"].PutValue(30);
        sheet.Cells["B3"].PutValue(45);
        sheet.Cells["B4"].PutValue(25);

        // 3. Add a pie chart
        int chartIndex = sheet.Charts.Add(ChartType.Pie, 6, 0, 25, 10);
        Chart chart = sheet.Charts[chartIndex];

        // Set data source for the chart
        chart.NSeries.Add("B2:B4", true);
        chart.NSeries.CategoryData = "A2:A4";

        // 4. Define expected colors for each slice (RGB)
        Color[] expectedColors = new Color[]
        {
            Color.FromArgb(79, 129, 189),   // Apple
            Color.FromArgb(192, 80, 77),   // Banana
            Color.FromArgb(155, 187, 89)   // Cherry
        };

        // 5. Apply custom colors to each chart point
        ChartPointCollection points = chart.NSeries[0].Points;
        for (int i = 0; i < points.Count && i < expectedColors.Length; i++)
        {
            ChartPoint pt = points[i];
            pt.Area.ForegroundColor = expectedColors[i];
        }

        // 6. Force chart calculation (necessary for some properties)
        chart.Calculate();

        // 7. Verify that the colors applied to each slice match the expected values
        bool allMatch = true;
        for (int i = 0; i < points.Count && i < expectedColors.Length; i++)
        {
            ChartPoint pt = points[i];
            Color actual = pt.Area.ForegroundColor;
            Color expected = expectedColors[i];

            if (actual.ToArgb() != expected.ToArgb())
            {
                allMatch = false;
                Console.WriteLine($"Slice {i + 1} color mismatch:");
                Console.WriteLine($"  Expected: R={expected.R}, G={expected.G}, B={expected.B}");
                Console.WriteLine($"  Actual  : R={actual.R}, G={actual.G}, B={actual.B}");
            }
            else
            {
                Console.WriteLine($"Slice {i + 1} color verified: R={actual.R}, G={actual.G}, B={actual.B}");
            }
        }

        Console.WriteLine(allMatch
            ? "All slice colors match the expected RGB values."
            : "One or more slice colors did not match the expected values.");

        // 8. Save the workbook (optional, for visual inspection)
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
