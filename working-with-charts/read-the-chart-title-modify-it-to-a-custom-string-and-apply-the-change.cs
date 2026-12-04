// Title: Replace all chart titles with a custom text in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells replace chart title in each worksheet | programmatically set custom chart title for all charts in an Excel workbook using Aspose.Cells | read existing chart title text before updating with Aspose.Cells .NET | iterate through charts in a workbook and change title visibility Aspose.Cells | save modified Excel file after updating chart titles with Aspose.Cells C#
// Tags: Aspose.Cells modify chart title | C# update Excel chart titles | Aspose.Cells iterate worksheets charts | set chart title visibility Aspose.Cells | save workbook after chart changes Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartTitleModifier
{
    // The example loads an input.xlsx workbook with Aspose.Cells, loops through every worksheet and each chart, reads the current Title.Text, prints it, assigns the constant "Custom Chart Title" to Title.Text, ensures Title.IsVisible is true, flags modifications, and saves the workbook as output.xlsx when any titles were changed, handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Flag to indicate whether any title was changed
                bool titleChanged = false;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all charts in the worksheet using index to avoid missing Index property
                    for (int i = 0; i < sheet.Charts.Count; i++)
                    {
                        Chart chart = sheet.Charts[i];

                        // Access the chart title (always instantiated)
                        Title chartTitle = chart.Title;

                        // Read the existing title text (may be empty)
                        string originalText = chartTitle.Text ?? string.Empty;
                        Console.WriteLine($"Original title in sheet \"{sheet.Name}\", chart index {i}: \"{originalText}\"");

                        // Define the new custom title
                        const string newTitle = "Custom Chart Title";

                        // Apply the new title and make sure it is visible
                        chartTitle.Text = newTitle;
                        chartTitle.IsVisible = true;
                        titleChanged = true;

                        Console.WriteLine($"Updated title to: \"{newTitle}\"");
                    }
                }

                if (titleChanged)
                {
                    // Save the modified workbook
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                }
                else
                {
                    Console.WriteLine("No charts with titles were found. Workbook was not modified.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
