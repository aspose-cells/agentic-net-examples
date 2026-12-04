// Title: Loop through every chart in an Excel workbook and set each legend entry fill to none with Aspose.Cells for .NET
// Common Searches: c# Aspose.Cells iterate all worksheets and charts to clear legend entry fill | how to disable legend text background for each series in an Excel chart using Aspose.Cells | batch update chart legends to no fill in a workbook with Aspose.Cells .NET API | remove legend entry fill from all charts programmatically in C# | set IsTextNoFill property for chart legend entries across an entire workbook
// Tags: loop over workbook charts Aspose.Cells | set legend entry IsTextNoFill C# | clear chart legend background .NET | batch modify chart legends Aspose.Cells | remove legend text fill Excel series

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SetLegendEntryFillNone
{
    // The example loads an Excel file, loops through each worksheet and every chart it contains, accesses each series' LegendEntry, sets the IsTextNoFill flag to true (removing any fill), and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: SetLegendEntryFillNone <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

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

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all charts in the current worksheet
                    foreach (Chart chart in sheet.Charts)
                    {
                        // Iterate through all series (NSeries) of the chart
                        for (int i = 0; i < chart.NSeries.Count; i++)
                        {
                            // Access the legend entry for the current series
                            LegendEntry legendEntry = chart.NSeries[i].LegendEntry;

                            // Set the legend entry text fill to none
                            legendEntry.IsTextNoFill = true;

                            // Optionally, you can also clear background fill if needed
                            // legendEntry.BackgroundMode = BackgroundMode.Transparent;
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
