// Title: How to add a line chart with data labels to every worksheet in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add line chart to each worksheet in a workbook | programmatically create line charts for all sheets using Aspose.Cells .NET | show data labels on line chart series with Aspose.Cells C#
// Tags: add line chart to worksheet Aspose.Cells | assign series data range Aspose.Cells C# | enable data labels for chart series Aspose.Cells | generate A1 style range address Aspose.Cells | iterate workbook worksheets Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example loads an existing Excel file, loops through every worksheet, determines the used data range, builds A1‑style addresses for category and value columns, adds a line chart to each sheet, sets the series and category data, enables value data labels, applies a sheet‑specific title, and saves the modified workbook. A helper method converts zero‑based column indexes to Excel column letters.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = "output.xlsx";

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Iterate through each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                try
                {
                    // Determine the used range of the worksheet
                    int firstRow = sheet.Cells.MinRow;
                    int lastRow = sheet.Cells.MaxRow;
                    int firstCol = sheet.Cells.MinColumn;
                    int lastCol = sheet.Cells.MaxColumn;

                    // Require at least two columns (category + value)
                    if (lastCol - firstCol < 1)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" does not contain enough columns for a line chart. Skipping.");
                        continue;
                    }

                    // Build address strings (Excel A1 style, 1‑based)
                    string categoryRange = $"{GetColumnLetter(firstCol + 1)}{firstRow + 1}:{GetColumnLetter(firstCol + 1)}{lastRow + 1}";
                    string valueRange = $"{GetColumnLetter(firstCol + 2)}{firstRow + 1}:{GetColumnLetter(firstCol + 2)}{lastRow + 1}";

                    // Add a line chart to the worksheet
                    // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                    int chartIndex = sheet.Charts.Add(ChartType.Line, 5, 0, 20, 10);
                    Chart chart = sheet.Charts[chartIndex];

                    // Set the data source for the chart
                    chart.NSeries.Add(valueRange, true);          // Values
                    chart.NSeries.CategoryData = categoryRange;   // Categories (X‑axis)

                    // Enable data labels (linking to cells is not supported in this version)
                    Series series = chart.NSeries[0];
                    series.DataLabels.ShowValue = true;           // Show the label

                    // Optional: give the chart a title
                    chart.Title.Text = $"Line Chart – {sheet.Name}";
                    chart.Title.IsVisible = true;

                    Console.WriteLine($"Added line chart to worksheet \"{sheet.Name}\" using data range {valueRange}.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing worksheet \"{sheet.Name}\": {ex.Message}");
                }
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (string.IsNullOrEmpty(outputDir))
                outputDir = Directory.GetCurrentDirectory();

            if (!Directory.Exists(outputDir))
                Directory.CreateDirectory(outputDir);

            // Save the modified workbook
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
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }

    // Helper method to convert a zero‑based column index to an Excel column letter (e.g., 0 -> A)
    private static string GetColumnLetter(int columnIndex)
    {
        const int letters = 26;
        string columnLetter = string.Empty;
        int dividend = columnIndex;

        while (dividend > 0)
        {
            int modulo = (dividend - 1) % letters;
            columnLetter = Convert.ToChar('A' + modulo) + columnLetter;
            dividend = (dividend - modulo) / letters;
        }

        // If columnIndex was 0, return "A"
        return string.IsNullOrEmpty(columnLetter) ? "A" : columnLetter;
    }
}
