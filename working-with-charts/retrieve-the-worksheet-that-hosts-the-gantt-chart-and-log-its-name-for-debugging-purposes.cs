// Title: Locate the worksheet hosting a Gantt chart and log its name using Aspose.Cells in C#
// Common Searches: c# find which worksheet contains a Gantt chart with Aspose.Cells | aspnet retrieve sheet name for Gantt chart in an Excel workbook | detect Gantt chart type in Aspose.Cells and get worksheet index | enumerate charts in a workbook to locate Gantt chart using C# | log host worksheet of a specific chart type in Aspose.Cells
// Tags: Aspose.Cells locate worksheet by chart type | C# enumerate workbook charts Aspose.Cells | chart type identification Aspose.Cells C# | log worksheet name for chart Aspose.Cells | Excel Gantt chart detection C# | retrieve sheet index of specific chart Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace GanttChartWorksheetFinder
{
    // The example loads an Excel workbook, iterates through each worksheet and its chart collection, checks each chart's Type property as a string for "Gantt", and writes the containing worksheet's name and index to the console, with error handling for missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path (command‑line argument or default).
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            // Verify that the file exists before attempting to load it.
            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: The workbook file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                bool ganttFound = false;

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    ChartCollection charts = sheet.Charts;

                    // Scan each chart in the worksheet.
                    for (int i = 0; i < charts.Count; i++)
                    {
                        Chart chart = charts[i];

                        // Aspose.Cells does not expose a ChartType.Gantt enum value.
                        // Detect a Gantt chart by checking the enum name as a string.
                        if (chart.Type.ToString().Equals("Gantt", StringComparison.OrdinalIgnoreCase))
                        {
                            Console.WriteLine($"Gantt chart found in worksheet: \"{sheet.Name}\" (Index: {sheet.Index})");
                            ganttFound = true;
                            // Uncomment the following line to stop after the first match.
                            // break;
                        }
                    }
                }

                if (!ganttFound)
                {
                    Console.WriteLine("No Gantt chart was found in any worksheet of the workbook.");
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.Error.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
