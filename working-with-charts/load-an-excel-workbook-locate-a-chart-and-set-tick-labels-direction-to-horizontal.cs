// Title: Set chart axis tick labels to horizontal orientation in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set chart axis tick labels horizontal | How to change Excel chart label direction to horizontal with Aspose.Cells | C# example for modifying CategoryAxis TickLabels orientation in Aspose.Cells | Set both category and value axis tick label direction to horizontal in Aspose.Cells chart
// Tags: Aspose.Cells chart tick label orientation | Excel chart axis label direction .NET | CategoryAxis TickLabels horizontal C# | ValueAxis TickLabels horizontal Aspose.Cells | modify chart axis labels Aspose.Cells C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

// Loads an Excel workbook, finds the first chart, sets the tick label direction of both the category and value axes to horizontal, and saves the updated file.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths. You can pass the input path as the first argument.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        if (args.Length > 0)
        {
            inputPath = args[0];
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(inputPath);

            // Verify that the workbook contains at least one worksheet.
            if (workbook.Worksheets.Count == 0)
            {
                Console.WriteLine("The workbook does not contain any worksheets.");
                return;
            }

            // Locate the first chart in the workbook (searching worksheet by worksheet).
            Chart targetChart = null;
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (ws.Charts.Count > 0)
                {
                    targetChart = ws.Charts[0];
                    break;
                }
            }

            if (targetChart == null)
            {
                Console.WriteLine("No chart was found in the workbook.");
                return;
            }

            // Set the tick labels direction to horizontal for both axes.
            targetChart.CategoryAxis.TickLabels.DirectionType = ChartTextDirectionType.Horizontal;
            targetChart.ValueAxis.TickLabels.DirectionType = ChartTextDirectionType.Horizontal;

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Tick label direction set to Horizontal. Workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing.
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
