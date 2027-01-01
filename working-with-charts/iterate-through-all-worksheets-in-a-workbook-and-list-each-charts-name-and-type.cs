// Title: C# example to enumerate all worksheets in an Excel workbook and output each chart’s name and ChartType using Aspose.Cells
// Common Searches: how to enumerate charts on each worksheet using Aspose.Cells for .NET | C# list chart names and their types from an Excel workbook with Aspose.Cells | retrieve chart collection details from all sheets in a .xlsx file using Aspose.Cells | sample code to get chart type for every chart in an Excel workbook using Aspose.Cells | Aspose.Cells iterate worksheets and print chart properties in C#
// Tags: Aspose.Cells chart enumeration C# | worksheet chart collection iteration Aspose.Cells | extract chart name and type Aspose.Cells | list Excel chart properties .NET | process charts across multiple worksheets Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ListChartsInWorkbook
{
    // The program loads a specified Excel file, loops through each worksheet, accesses the Charts collection, and prints the worksheet name followed by each chart's Name and ChartType. It includes error handling for missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            // If a path is supplied as a command‑line argument, use it; otherwise use a default name.
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Iterate through each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Worksheet: {sheet.Name}");

                    // The Charts collection holds all charts on the worksheet.
                    ChartCollection charts = sheet.Charts;

                    if (charts.Count == 0)
                    {
                        Console.WriteLine("  No charts found on this worksheet.");
                        continue;
                    }

                    // List each chart's name and type.
                    for (int i = 0; i < charts.Count; i++)
                    {
                        Chart chart = charts[i];
                        string chartName = chart.Name;
                        ChartType chartType = chart.Type;

                        Console.WriteLine($"  Chart {i + 1}:");
                        Console.WriteLine($"    Name: {chartName}");
                        Console.WriteLine($"    Type: {chartType}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
