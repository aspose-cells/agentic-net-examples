// Title: Log Excel shapes that reference error cells using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# find shapes linked to cells with #N/A error | How to generate a log of Excel shapes that reference error values with Aspose.Cells | Filter worksheet shapes by linked cell error type using Aspose.Cells API | Retrieve linked cell address of a shape and check for errors in C# | Create a report of problematic shapes in an Excel workbook with Aspose.Cells
// Tags: Aspose.Cells shape linked cell error detection | C# filter shapes by cell error value | log problematic Excel shapes Aspose.Cells | retrieve shape linked cell address .NET | Excel workbook shape error logging

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeErrorFilter
{
    // The example loads an Excel workbook with Aspose.Cells, iterates through each worksheet's ShapeCollection, obtains each shape's linked cell address, checks if the referenced cell contains an error value, and writes detailed information (worksheet name, shape name, type, linked cell, error value) to a log file. Shapes without linked cells or those that cause exceptions are safely ignored.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: ShapeErrorFilter.exe <input_excel_file> [output_log_file]");
                return;
            }

            string inputPath = args[0];
            string logPath = args.Length >= 2 ? args[1] : "ProblematicShapes.log";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                List<string> logLines = new List<string>();

                // Process each worksheet
                for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
                {
                    Worksheet worksheet = workbook.Worksheets[wsIndex];
                    ShapeCollection shapes = worksheet.Shapes;

                    foreach (Shape shape in shapes)
                    {
                        try
                        {
                            // Get linked cell address (A1 style, not a formula)
                            string linkedCellAddress = shape.GetLinkedCell(false, false);

                            if (string.IsNullOrEmpty(linkedCellAddress))
                                continue; // No linked cell

                            // Access the linked cell
                            Cell linkedCell = worksheet.Cells[linkedCellAddress];

                            // Check if the cell contains an error value
                            if (linkedCell.Type == CellValueType.IsError)
                            {
                                string shapeInfo = $"Worksheet: {worksheet.Name}, Shape Name: {shape.Name}, " +
                                                   $"Shape Type: {shape.AutoShapeType}, Linked Cell: {linkedCellAddress}, " +
                                                   $"Error Value: {linkedCell.StringValue}";
                                logLines.Add(shapeInfo);
                            }
                        }
                        catch (Exception shapeEx)
                        {
                            Console.WriteLine($"Warning: Could not process shape \"{shape.Name}\". {shapeEx.Message}");
                        }
                    }
                }

                // Output results
                if (logLines.Count == 0)
                {
                    Console.WriteLine("No shapes linked to error cells were found.");
                }
                else
                {
                    Console.WriteLine($"Found {logLines.Count} shape(s) linked to error cells. Writing to log file \"{logPath}\".");
                    File.WriteAllLines(logPath, logLines);
                    Console.WriteLine("Log file content:");
                    foreach (string line in logLines)
                        Console.WriteLine(line);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
