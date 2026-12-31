using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeZOrderReporter
{
    class Program
    {
        /// <summary>
        /// Entry point of the utility.
        /// Usage:
        ///   ShapeZOrderReporter.exe <inputWorkbookPath> [outputReportPath]
        /// If the output path is omitted, the report is written to the console only.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Error: No input workbook path supplied.");
                    Console.WriteLine("Usage: ShapeZOrderReporter.exe <inputWorkbookPath> [outputReportPath]");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args.Length > 1 ? args[1] : null;

                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook: {Path.GetFileName(inputPath)}");

                // Prepare a list to hold report lines (including header)
                List<string> reportLines = new List<string>();
                reportLines.Add("Worksheet,Shape Name,Z-Order Index");

                // Iterate through each worksheet
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Retrieve the Shapes collection
                    ShapeCollection shapes = worksheet.Shapes;

                    // If there are no shapes, continue to next worksheet
                    if (shapes == null || shapes.Count == 0)
                    {
                        Console.WriteLine($"Worksheet \"{worksheet.Name}\" contains no shapes.");
                        continue;
                    }

                    // Build a temporary list of shape info (Name + Z-order)
                    // In Aspose.Cells, the order of shapes in the collection reflects the Z‑order.
                    // Index 0 is the backmost shape, higher indexes are closer to the front.
                    List<(string Name, int ZOrder)> shapeInfos = new List<(string, int)>();

                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];
                        string name = shape.Name;

                        // Guard against empty or null names
                        if (string.IsNullOrWhiteSpace(name))
                        {
                            name = $"Shape_{i}";
                        }

                        shapeInfos.Add((name, i));
                    }

                    // Sort alphabetically by shape name
                    var sortedInfos = shapeInfos.OrderBy(si => si.Name, StringComparer.OrdinalIgnoreCase).ToList();

                    // Output to console and collect for file output
                    Console.WriteLine($"--- Worksheet: {worksheet.Name} ---");
                    foreach (var info in sortedInfos)
                    {
                        string line = $"Z-Order: {info.ZOrder}, Name: {info.Name}";
                        Console.WriteLine(line);
                        reportLines.Add($"{EscapeCsv(worksheet.Name)},{EscapeCsv(info.Name)},{info.ZOrder}");
                    }
                }

                // Write report to file if an output path was provided
                if (!string.IsNullOrWhiteSpace(outputPath))
                {
                    try
                    {
                        File.WriteAllLines(outputPath, reportLines);
                        Console.WriteLine($"Report successfully written to \"{outputPath}\"");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error writing report to file: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine("No output file specified; report displayed only on console.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Escapes a string for CSV output (handles commas and quotes).
        /// </summary>
        private static string EscapeCsv(string value)
        {
            if (value == null)
                return string.Empty;

            if (value.Contains(",") || value.Contains("\"") || value.Contains("\n"))
            {
                string escaped = value.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }

            return value;
        }
    }
}