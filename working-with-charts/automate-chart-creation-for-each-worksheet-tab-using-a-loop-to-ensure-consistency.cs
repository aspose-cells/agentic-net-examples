// Title: Create a consistent column chart on each worksheet of an Excel workbook with Aspose.Cells for .NET
// Common Searches: c# Aspose.Cells add column chart to every worksheet in a workbook | loop through worksheets and generate charts using Aspose.Cells .NET | automate chart creation for multiple Excel sheets with Aspose.Cells | Aspose.Cells create uniform chart style across all worksheets programmatically | how to ensure sample data exists before adding a chart with Aspose.Cells C#
// Tags: Aspose.Cells generate column chart per worksheet | C# loop worksheets chart creation Aspose | Excel uniform chart styling with Aspose.Cells | Aspose.Cells ensure worksheet data for chart | Aspose.Cells set chart title and axis programmatically

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example loads an existing workbook or creates a new one, guarantees that each worksheet contains Category and Value columns, then iterates through all worksheets to add a column chart referencing columns A and B. It applies consistent titles, fonts, colors, and axis labels, and finally saves the workbook with the generated charts.
class Program
{
    static void Main()
    {
        // Input and output file paths
        string inputPath = "InputWorkbook.xlsx";
        string outputPath = "OutputWorkbook_WithCharts.xlsx";

        Workbook workbook;

        // Load existing workbook if it exists; otherwise create a new one with sample data
        if (System.IO.File.Exists(inputPath))
        {
            workbook = new Workbook(inputPath);
        }
        else
        {
            workbook = new Workbook();

            // Ensure there is at least one worksheet (the default one)
            Worksheet defaultSheet = workbook.Worksheets[0];
            defaultSheet.Name = "Summary";

            // Add additional worksheets
            workbook.Worksheets.Add("Sales");
            workbook.Worksheets.Add("Expenses");

            // Populate each worksheet with sample data
            PopulateSampleData(defaultSheet);
            PopulateSampleData(workbook.Worksheets["Sales"]);
            PopulateSampleData(workbook.Worksheets["Expenses"]);
        }

        // Loop through every worksheet and create a consistent chart
        for (int i = 0; i < workbook.Worksheets.Count; i++)
        {
            Worksheet sheet = workbook.Worksheets[i];

            // Verify that the sheet contains data in columns A and B; if not, add sample data
            EnsureDataExists(sheet);

            // Determine the last row that contains data
            int lastDataRow = sheet.Cells.MaxDataRow; // zero‑based index
            if (lastDataRow < 1)
                continue; // No data to chart

            // Define the data ranges (Excel style, 1‑based)
            string valueRange = $"B2:B{lastDataRow + 1}";
            string categoryRange = $"A2:A{lastDataRow + 1}";

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data source for the chart
            chart.NSeries.Add(valueRange, true);
            chart.NSeries.CategoryData = categoryRange;

            // Basic chart customizations for consistency
            chart.Title.Text = $"{sheet.Name} Chart";
            chart.Title.Font.IsBold = true;
            chart.Title.Font.Size = 12;
            chart.ShowLegend = false;

            // Plot area appearance
            chart.PlotArea.Area.ForegroundColor = Color.LightYellow;
            chart.PlotArea.Border.IsVisible = false;

            // Chart area appearance
            chart.ChartArea.Border.IsVisible = false;

            // Legend (even though hidden) positioning for future use
            chart.Legend.Position = LegendPositionType.Bottom;
            chart.Legend.IsOverLay = false;

            // Axis titles
            chart.CategoryAxis.Title.Text = "Category";
            chart.ValueAxis.Title.Text = "Value";

            // Optional: ensure the chart fits within the defined range
            chart.AutoScaling = true;
        }

        // Save the workbook with the newly created charts
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved successfully to \"{outputPath}\"");
    }

    // Populates a worksheet with simple sample data (Category / Value)
    static void PopulateSampleData(Worksheet sheet)
    {
        sheet.Cells["A1"].PutValue("Category");
        sheet.Cells["B1"].PutValue("Value");

        string[] categories = { "A", "B", "C", "D", "E" };
        Random rnd = new Random();

        for (int row = 0; row < categories.Length; row++)
        {
            sheet.Cells[row + 1, 0].PutValue(categories[row]); // Column A
            sheet.Cells[row + 1, 1].PutValue(rnd.Next(10, 100)); // Column B
        }
    }

    // Ensures that a worksheet has at least the required data; if missing, adds sample data
    static void EnsureDataExists(Worksheet sheet)
    {
        // Check for header presence
        bool hasHeaderA = sheet.Cells["A1"].Value != null;
        bool hasHeaderB = sheet.Cells["B1"].Value != null;

        // If either header is missing or there are no data rows, populate with sample data
        if (!hasHeaderA || !hasHeaderB || sheet.Cells.MaxDataRow < 1)
        {
            PopulateSampleData(sheet);
        }
    }
}
