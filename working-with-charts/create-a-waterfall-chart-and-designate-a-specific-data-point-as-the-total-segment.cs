// Title: Create a Waterfall chart in C# with Aspose.Cells and mark a specific point as the total segment
// Common Searches: Aspose.Cells C# how to mark a point as total in a waterfall chart | C# generate Excel waterfall chart and set IsTotal for total column using Aspose.Cells | example code for adding a total segment to a waterfall chart with Aspose.Cells for .NET | using dynamic object to set IsTotal property on chart series point in Aspose.Cells | Aspose.Cells waterfall chart total data label C# tutorial
// Tags: waterfall chart creation Aspose.Cells C# | set total segment IsTotal Aspose.Cells chart | chart series point customization Aspose.Cells | Excel waterfall chart generation .NET | dynamic property access Aspose.Cells series point

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a new workbook, populates it with sample data, adds a Waterfall chart covering the data range, and uses a dynamic object to mark the "Total" point as a total segment by setting its IsTotal property and enabling its value label, then saves the file as WaterfallChart.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -------------------------------------------------
            // 1. Populate sample data for the waterfall chart
            // -------------------------------------------------
            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Value");

            // Data rows
            cells["A2"].PutValue("Revenue");
            cells["B2"].PutValue(120); // Positive value

            cells["A3"].PutValue("Cost");
            cells["B3"].PutValue(-40); // Negative value

            cells["A4"].PutValue("Profit");
            cells["B4"].PutValue(30); // Positive value

            cells["A5"].PutValue("Total");
            cells["B5"].PutValue(0); // Placeholder – will be marked as total segment

            // -------------------------------------------------
            // 2. Add a Waterfall chart
            // -------------------------------------------------
            // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
            int chartIndex = sheet.Charts.Add(ChartType.Waterfall, 7, 0, 25, 8);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart (including headers)
            chart.NSeries.Add("B2:B5", true);

            // Set chart title
            chart.Title.Text = "Waterfall Chart Example";

            // -------------------------------------------------
            // 3. Designate the "Total" data point as the total segment
            // -------------------------------------------------
            Series series = chart.NSeries[0];
            int totalPointIndex = 3; // Zero‑based index of the "Total" point

            try
            {
                // Use dynamic to avoid compile‑time errors if the properties are unavailable in the current version
                dynamic totalPoint = series.Points[totalPointIndex];
                totalPoint.IsTotal = true;                     // Mark as total segment
                totalPoint.DataLabel.ShowValue = true;         // Show value label
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Warning: Unable to set total segment properties – {ex.Message}");
            }

            // -------------------------------------------------
            // 4. Save the workbook
            // -------------------------------------------------
            string outputPath = "WaterfallChart.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
