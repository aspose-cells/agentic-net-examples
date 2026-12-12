// Title: Dynamically set an Excel progress bar chart title to the current project phase using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# read cell value and use it as chart title | How to update Excel chart title based on worksheet cell with Aspose.Cells | Set progress bar chart title to project phase in .NET using Aspose.Cells | Programmatically change Excel chart title visibility and text in C#
// Tags: modify chart title Aspose.Cells C# | use cell value for chart title Aspose.Cells | progress bar chart title customization Aspose.Cells | Excel chart title formatting Aspose.Cells | dynamic chart title based on worksheet cell Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ProgressBarChartUpdater
{
    // The example loads an Excel workbook, reads the current project phase from cell B1, accesses the first chart on the first worksheet, makes the chart title visible, sets its text to include the phase, applies font styling and alignment, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Define default file names. These can be overridden via command‑line arguments.
            string inputFile = "ProgressBar.xlsx";
            string outputFile = "ProgressBarUpdated.xlsx";

            if (args.Length > 0)
                inputFile = args[0];
            if (args.Length > 1)
                outputFile = args[1];

            try
            {
                // Load the workbook. Throws if the file does not exist or is invalid.
                Workbook workbook = new Workbook(inputFile);

                // Assume the chart resides on the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // Determine the current project phase.
                // The phase is expected to be stored in cell B1 (you can change this
                // reference to match your template).
                // -----------------------------------------------------------------
                string phaseCellAddress = "B1";
                Cell phaseCell = worksheet.Cells[phaseCellAddress];
                string currentPhase = phaseCell.StringValue?.Trim();

                if (string.IsNullOrEmpty(currentPhase))
                {
                    Console.WriteLine($"Warning: Cell {phaseCellAddress} does not contain a valid phase string. Using 'Unknown'.");
                    currentPhase = "Unknown";
                }

                // -----------------------------------------------------------------
                // Locate the progress bar chart.
                // If there are multiple charts, you may need a more sophisticated
                // search (e.g., by name). Here we use the first chart in the collection.
                // -----------------------------------------------------------------
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("Error: No charts found on the worksheet.");
                    return;
                }

                Chart progressChart = worksheet.Charts[0];

                // -----------------------------------------------------------------
                // Update the chart title dynamically.
                // The Title object inherits from ChartTextFrame, providing the Text property.
                // -----------------------------------------------------------------
                progressChart.Title.IsVisible = true;
                progressChart.Title.Text = $"Project Progress – {currentPhase} Phase";

                // Optional: customize appearance (font, color, alignment) if desired.
                progressChart.Title.Font.Name = "Arial";
                progressChart.Title.Font.Size = 12;
                progressChart.Title.Font.Color = System.Drawing.Color.DarkBlue;
                progressChart.Title.TextHorizontalAlignment = TextAlignmentType.Center;

                // Save the modified workbook.
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Chart title updated successfully. Output saved to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                // Propagate any unexpected errors with a clear message.
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
