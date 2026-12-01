// Title: Enable automatic Y‑axis units on Excel chart value axis using Aspose.Cells for .NET
// Common Searches: Aspose.Cells set chart Y axis to automatic display units in C# | C# code to enable automatic major and minor units for Excel chart value axis with Aspose.Cells | How to make Excel chart Y‑axis scaling automatic using Aspose.Cells .NET library | Remove custom display unit and let Excel decide Y axis units in Aspose.Cells chart | Set ValueAxis.IsAutomaticMinValue true in Aspose.Cells chart example
// Tags: automatic Y axis scaling Aspose.Cells | chart value axis automatic limits C# | display unit none Aspose.Cells chart | IsAutomaticMajorUnit property Aspose.Cells | Excel chart axis formatting .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace EnableAutomaticYAxisUnits
{
    // The example loads an Excel workbook, iterates through each worksheet and its charts, and configures the chart's value (Y) axis to use automatic minimum, maximum, major, and minor units. It sets the display unit to None, hides the explicit unit label, clears any custom display unit, and then saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Resolve input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            try
            {
                // Load the workbook (throws if file does not exist or is invalid)
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Iterate through all charts in the worksheet
                    foreach (Chart chart in sheet.Charts)
                    {
                        // Work with the value (Y) axis of the chart
                        Axis yAxis = chart.ValueAxis;

                        // Enable automatic calculation of axis limits and units
                        yAxis.IsAutomaticMinValue = true;
                        yAxis.IsAutomaticMaxValue = true;
                        yAxis.IsAutomaticMajorUnit = true;
                        yAxis.IsAutomaticMinorUnit = true;

                        // Ensure the display unit is set to automatic (None means Excel will decide)
                        yAxis.DisplayUnit = DisplayUnitType.None;
                        yAxis.IsDisplayUnitLabelShown = false; // hide explicit label; Excel will show it when needed

                        // Optional: clear any custom unit that might have been set previously
                        yAxis.CustomDisplayUnit = 0;
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\" with automatic Y‑axis units enabled.");
            }
            catch (Exception ex)
            {
                // Report any failure without swallowing the exception
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
