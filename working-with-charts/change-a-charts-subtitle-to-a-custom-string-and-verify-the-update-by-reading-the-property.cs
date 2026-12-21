// Title: How to set and verify a custom subtitle on a column chart in an ODS workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set subtitle on chart and read it back after saving | verify chart subtitle persistence in ODS file with Aspose.Cells | C# example for customizing chart subtitle font in ODS workbook | read chart.SubTitle.Text property after workbook reload Aspose.Cells | add subtitle to column chart using Aspose.Cells for .NET
// Tags: chart subtitle assignment Aspose.Cells | ODS chart subtitle retrieval | column chart subtitle formatting | chart subtitle persistence verification | Aspose.Cells chart subtitle API

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, fills it with data, adds a column chart, assigns a custom subtitle with bold formatting, saves the file as ODS, reloads the workbook, reads the subtitle back, and confirms that the saved subtitle matches the expected value.
class Program
{
    static void Main()
    {
        const string filePath = "ChartWithSubtitle.ods";
        const string expectedSubtitle = "Custom Chart Subtitle";

        try
        {
            // 1. Create a new workbook and populate sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            cells["A1"].PutValue("Category");
            cells["A2"].PutValue("A");
            cells["A3"].PutValue("B");
            cells["A4"].PutValue("C");

            cells["B1"].PutValue("Value");
            cells["B2"].PutValue(10);
            cells["B3"].PutValue(20);
            cells["B4"].PutValue(30);

            // 2. Add a column chart
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];

            // Set data series
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // Set main title (optional)
            chart.Title.Text = "Sample Chart";

            // 3. Set the subtitle
            chart.SubTitle.Text = expectedSubtitle;
            chart.SubTitle.Font.Size = 12;
            chart.SubTitle.Font.IsBold = true;

            // Save as ODS (subtitle is supported for ODS files)
            workbook.Save(filePath, SaveFormat.Ods);
            Console.WriteLine($"Workbook saved to '{filePath}'. Subtitle set to \"{expectedSubtitle}\".");

            // 4. Reload the workbook to verify the subtitle persisted
            Workbook loadedWorkbook = new Workbook(filePath);
            Chart loadedChart = loadedWorkbook.Worksheets[0].Charts[chartIndex];

            string actualSubtitle = loadedChart.SubTitle.Text;
            Console.WriteLine($"Subtitle read from saved file: \"{actualSubtitle}\"");

            // 5. Verify
            if (actualSubtitle == expectedSubtitle)
            {
                Console.WriteLine("Verification succeeded: Subtitle matches the expected value.");
            }
            else
            {
                Console.WriteLine("Verification failed: Subtitle does not match the expected value.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
