using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeOnlyWorksheetFlagger
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects at least one argument: the path to the Excel workbook to analyze.
        /// Optionally a second argument can be supplied: the path to a text file where the report will be saved.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            Console.WriteLine("=== Shape‑Only Worksheet Flagger ===");

            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ShapeOnlyWorksheetFlagger <inputWorkbookPath> [outputReportPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : null;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook. Aspose.Cells automatically detects the format.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{Path.GetFileName(inputPath)}\" loaded successfully.");
                Console.WriteLine($"Total worksheets: {workbook.Worksheets.Count}");

                // Prepare a report builder.
                System.Text.StringBuilder reportBuilder = new System.Text.StringBuilder();
                reportBuilder.AppendLine("Shape‑Only Worksheet Report");
                reportBuilder.AppendLine($"Workbook: {Path.GetFileName(inputPath)}");
                reportBuilder.AppendLine($"Generated: {DateTime.Now}");
                reportBuilder.AppendLine();

                bool anyFlagged = false;

                // Iterate through each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // MaxDataRow returns -1 when there is no cell containing data.
                    int maxDataRow = sheet.Cells.MaxDataRow;
                    // ShapeCollection.Count gives the number of shapes on the sheet.
                    int shapeCount = sheet.Shapes.Count;

                    // Flag condition: no data rows but at least one shape.
                    if (maxDataRow == -1 && shapeCount > 0)
                    {
                        anyFlagged = true;
                        string message = $"[FLAG] Worksheet \"{sheet.Name}\" (Index {sheet.Index}) has MaxDataRow = -1 and {shapeCount} shape(s).";
                        Console.WriteLine(message);
                        reportBuilder.AppendLine(message);
                    }
                    else
                    {
                        string message = $"Worksheet \"{sheet.Name}\" (Index {sheet.Index}) – MaxDataRow: {maxDataRow}, Shapes: {shapeCount}.";
                        Console.WriteLine(message);
                    }
                }

                if (!anyFlagged)
                {
                    string noFlagMsg = "No worksheets meet the shape‑only criteria.";
                    Console.WriteLine(noFlagMsg);
                    reportBuilder.AppendLine(noFlagMsg);
                }

                // If an output path is supplied, write the report.
                if (!string.IsNullOrWhiteSpace(outputPath))
                {
                    try
                    {
                        File.WriteAllText(outputPath, reportBuilder.ToString());
                        Console.WriteLine($"Report written to \"{outputPath}\".");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error writing report to \"{outputPath}\": {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine("\n--- Report ---");
                    Console.WriteLine(reportBuilder.ToString());
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}