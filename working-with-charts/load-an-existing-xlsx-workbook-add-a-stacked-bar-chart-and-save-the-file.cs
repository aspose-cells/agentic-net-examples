// Title: Insert a stacked bar chart into an existing XLSX workbook with Aspose.Cells for .NET and save the file
// Common Searches: C# Aspose.Cells add stacked bar chart to an existing Excel workbook | How to create a stacked bar chart in a loaded XLSX file using Aspose.Cells | Aspose.Cells .NET insert chart into a worksheet and save the workbook | Set chart position by rows and columns with Aspose.Cells C# example | Add multiple data series to a stacked bar chart using Aspose.Cells | Load workbook, add chart, and export to a new file with Aspose.Cells
// Tags: stacked bar chart insertion Aspose.Cells | insert chart into existing XLSX C# | chart placement rows columns Aspose.Cells | define NSeries data range Aspose.Cells | export workbook with chart Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample loads an existing XLSX file, accesses the first worksheet, inserts a stacked bar chart positioned between rows 5‑20 and columns 0‑10, sets a title, adds two data series from columns B and C, assigns category labels from column A, and saves the modified workbook as a new XLSX file, with error handling for missing files and runtime exceptions.
class Program
{
    static void Main()
    {
        // Path to the existing workbook (must exist in the same folder as the executable)
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (you can change the index as needed)
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // Add a stacked bar chart
            // ------------------------------------------------------------
            // Define the position of the chart (rows and columns are zero‑based)
            // Upper‑left corner at row 5, column 0; lower‑right corner at row 20, column 10
            int chartIndex = sheet.Charts.Add(ChartType.BarStacked, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Optional: give the chart a title
            chart.Title.Text = "Stacked Bar Chart";

            // Assume the worksheet already contains data in columns B and C (for example)
            // Add the first data series (e.g., values in B2:B5)
            chart.NSeries.Add("B2:B5", true);
            // Add the second data series (e.g., values in C2:C5)
            chart.NSeries.Add("C2:C5", true);

            // Optional: set the category (X‑axis) labels from column A (A2:A5)
            chart.NSeries.CategoryData = "A2:A5";

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
