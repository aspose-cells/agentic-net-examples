// Title: Display custom text data labels from a worksheet range in an Aspose.Cells column chart using C#
// Common Searches: Aspose.Cells C# column chart show custom label text from another column | How to link data label source to a cell range in Aspose.Cells chart | Hide numeric values and use custom strings for data labels in Aspose.Cells | Set DataLabels.LinkedSource property for a series in Aspose.Cells C#
// Tags: Aspose.Cells custom data labels from cell range | DataLabels.LinkedSource property C# | column chart hide series values show custom labels | link chart data labels to separate worksheet column | save workbook as XLSX with Aspose.Cells OoxmlSaveOptions

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example creates a workbook, adds categories, values, and custom label strings in a separate column, builds a column chart, configures the series to hide numeric values and display the linked custom text from the range C2:C4 as data labels, and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            ws.Name = "Data";

            // -------------------------
            // Populate source data
            // -------------------------
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["A2"].PutValue("A");
            ws.Cells["A3"].PutValue("B");
            ws.Cells["A4"].PutValue("C");

            ws.Cells["B1"].PutValue("Value");
            ws.Cells["B2"].PutValue(100);
            ws.Cells["B3"].PutValue(200);
            ws.Cells["B4"].PutValue(300);

            // -------------------------
            // Custom label strings stored in a separate range (column C)
            // -------------------------
            ws.Cells["C1"].PutValue("CustomLabel");
            ws.Cells["C2"].PutValue("One Hundred");
            ws.Cells["C3"].PutValue("Two Hundred");
            ws.Cells["C4"].PutValue("Three Hundred");

            // -------------------------
            // Add a column chart
            // -------------------------
            int chartIdx = ws.Charts.Add(ChartType.Column, 6, 0, 20, 10);
            Chart chart = ws.Charts[chartIdx];

            // Set the data range for the series and categories
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // -------------------------
            // Configure data labels to display the custom text from C2:C4
            // -------------------------
            Series series = chart.NSeries[0];
            series.DataLabels.ShowValue = false;       // Hide the default numeric value
            series.DataLabels.ShowCellRange = true;    // Enable showing cell range as label
            series.DataLabels.LinkedSource = "C2:C4";  // Link to the custom text range
            series.DataLabels.Font.Color = Color.Blue;
            series.DataLabels.Font.Size = 10;
            series.DataLabels.Position = LabelPositionType.OutsideEnd;

            // -------------------------
            // Save the workbook (auto‑create output directory)
            // -------------------------
            string outputPath = "Output/CustomDataLabelsDemo.xlsx";

            // Ensure the output directory exists (CreateDirectory option will also handle it)
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!Directory.Exists(outputDir))
                Directory.CreateDirectory(outputDir);

            // Use OoxmlSaveOptions for XLSX format
            OoxmlSaveOptions saveOptions = new OoxmlSaveOptions
            {
                CreateDirectory = true
            };
            workbook.Save(outputPath, saveOptions);

            Console.WriteLine($"Workbook saved successfully to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
