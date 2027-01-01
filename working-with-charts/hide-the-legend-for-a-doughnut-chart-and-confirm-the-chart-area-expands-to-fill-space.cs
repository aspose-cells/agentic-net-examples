// Title: Hide the legend and make the plot area fill the chart area of a doughnut chart using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# hide legend in doughnut chart | Set plot area to match chart area with Aspose.Cells | Remove legend and expand plot area for a doughnut chart in .NET | Aspose.Cells example for full-size plot area in chart | C# Aspose.Cells doughnut chart without legend and full plot area
// Tags: hide chart legend Aspose.Cells C# | full-size plot area Aspose.Cells doughnut chart | disable automatic plot area sizing Aspose.Cells | align plot area to chart area Aspose.Cells | save workbook as XLSX Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, adds fruit data, inserts a doughnut chart, hides its legend via Legend.IsDeleted, disables automatic plot area sizing, then sets the PlotArea dimensions to equal the ChartArea and aligns it to the top‑left corner, finally saving the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // -----------------------------
            // 1. Populate sample data for a doughnut chart
            // -----------------------------
            // Categories
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["A4"].PutValue("Cherry");
            sheet.Cells["A5"].PutValue("Date");

            // Values
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["B2"].PutValue(30);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(25);
            sheet.Cells["B5"].PutValue(15);

            // -----------------------------
            // 2. Add a doughnut chart
            // -----------------------------
            // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
            int chartIndex = sheet.Charts.Add(ChartType.Doughnut, 7, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:B5", true);          // Values
            chart.NSeries.CategoryData = "A2:A5";     // Categories

            // Give the chart a title (optional)
            chart.Title.Text = "Fruit Distribution";

            // -----------------------------
            // 3. Hide the legend
            // -----------------------------
            // The Legend object has an IsDeleted property that removes it from the chart.
            chart.Legend.IsDeleted = true;
            Console.WriteLine("Legend hidden: " + chart.Legend.IsDeleted);

            // -----------------------------
            // 4. Expand the PlotArea to fill the entire ChartArea
            // -----------------------------
            // Disable automatic sizing first
            chart.PlotArea.IsAutomaticSize = false;

            // Make the PlotArea the same size as the ChartArea
            chart.PlotArea.Width = chart.ChartArea.Width;
            chart.PlotArea.Height = chart.ChartArea.Height;

            // Optionally, align the PlotArea to the top‑left corner of the ChartArea
            chart.PlotArea.XRatioToChart = 0.0; // 0% from left
            chart.PlotArea.YRatioToChart = 0.0; // 0% from top

            Console.WriteLine("PlotArea size set to ChartArea size:");
            Console.WriteLine($"PlotArea Width = {chart.PlotArea.Width}, Height = {chart.PlotArea.Height}");

            // -----------------------------
            // 5. Save the workbook
            // -----------------------------
            string outFile = "DoughnutChart_NoLegend_FullPlotArea.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
