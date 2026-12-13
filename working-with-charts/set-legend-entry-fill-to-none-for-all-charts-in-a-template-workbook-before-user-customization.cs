// Title: Remove fill from chart legend entries in all worksheets of an Excel template using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set chart legend entry fill to none for every series | How to clear legend background for all charts in an Excel workbook with Aspose.Cells | Iterate through worksheets and charts to disable legend text fill using Aspose.Cells | Aspose.Cells remove legend entry fill in a template workbook before user customization | Set IsTextNoFill on chart series legend entries in C# with Aspose.Cells
// Tags: Aspose.Cells chart legend no fill | C# remove legend entry background | set IsTextNoFill series legend Aspose.Cells | iterate all charts workbook Aspose.Cells | template workbook chart customization C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace LegendEntryFillNone
{
    // The example loads a template workbook, loops through each worksheet and its charts, accesses every series' LegendEntry, sets IsTextNoFill to true (optionally making the background transparent), and saves the modified workbook as a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string templatePath = "template.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the template file exists
            if (!System.IO.File.Exists(templatePath))
            {
                Console.WriteLine($"Template file not found: {templatePath}");
                return;
            }

            try
            {
                // Load the workbook from the template
                Workbook workbook = new Workbook(templatePath);

                // Iterate through all worksheets
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Iterate through all charts on the worksheet
                    foreach (Chart chart in worksheet.Charts)
                    {
                        // Iterate through each series (NSeries) in the chart
                        foreach (Series series in chart.NSeries)
                        {
                            // Access the legend entry for the series
                            LegendEntry legendEntry = series.LegendEntry;

                            // Set the legend entry text fill to none
                            legendEntry.IsTextNoFill = true;

                            // Optionally, make the background transparent as well
                            // legendEntry.BackgroundMode = BackgroundMode.Transparent;
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
