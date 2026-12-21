// Title: Load an XLSX workbook from a file path and get the first chart object with Aspose.Cells for .NET
// Common Searches: C# code to open an .xlsx file with Aspose.Cells and read the first chart on the first worksheet | How to retrieve chart name and type from an Excel workbook using Aspose.Cells in .NET | Aspose.Cells example for loading a workbook from disk and accessing its first chart series | Reading chart data from an XLSX file with Aspose.Cells in a C# console application | Validate that a worksheet contains charts before accessing them using Aspose.Cells API
// Tags: load xlsx workbook Aspose.Cells C# | access first worksheet chart Aspose.Cells | retrieve chart name type Aspose.Cells | enumerate chart series Aspose.Cells | check worksheet has charts Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartDemo
{
    // The sample validates command‑line arguments, ensures the specified XLSX file exists, loads it into an Aspose.Cells Workbook, verifies the workbook contains at least one worksheet and that the first worksheet has charts, then obtains the first Chart object, prints its name, type, and any series details, and gracefully handles exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsChartDemo <path-to-xlsx-file>");
                return;
            }

            string filePath = args[0];

            // Verify that the file exists before attempting to load it
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: The file \"{filePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file path
                Workbook workbook = new Workbook(filePath);

                // Ensure the workbook contains at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: The workbook does not contain any worksheets.");
                    return;
                }

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one chart
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("The first worksheet does not contain any charts.");
                    return;
                }

                // Obtain the first chart object
                Chart firstChart = worksheet.Charts[0];

                // Output basic information about the chart
                Console.WriteLine("First chart details:");
                Console.WriteLine($"- Name: {firstChart.Name}");
                Console.WriteLine($"- Type: {firstChart.Type}");

                // The following properties are not available in all versions of Aspose.Cells.
                // If needed, they can be accessed via the chart's Position object or other APIs.
                // Console.WriteLine($"- Position: Upper-left cell = Row {firstChart.UpperLeftRow}, Column {firstChart.UpperLeftColumn}");
                // Console.WriteLine($"- Size: Height = {firstChart.Height}, Width = {firstChart.Width}");

                // List series names and values if any
                if (firstChart.NSeries.Count > 0)
                {
                    Console.WriteLine("Series in the chart:");
                    for (int i = 0; i < firstChart.NSeries.Count; i++)
                    {
                        Series series = firstChart.NSeries[i];
                        Console.WriteLine($"  Series {i + 1}: Name = {series.Name}, Values = {series.Values}");
                    }
                }
                else
                {
                    Console.WriteLine("The chart does not contain any data series.");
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
