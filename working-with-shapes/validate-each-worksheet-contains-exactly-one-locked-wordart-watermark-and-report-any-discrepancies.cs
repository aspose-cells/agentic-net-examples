using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WorksheetWatermarkValidator
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage: WorksheetWatermarkValidator.exe <inputWorkbookPath> [<reportOutputPath>]
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Error: Input workbook path is required.");
                Console.WriteLine("Usage: WorksheetWatermarkValidator.exe <inputWorkbookPath> [<reportOutputPath>]");
                return;
            }

            string inputPath = args[0];
            string reportPath = args.Length >= 2 ? args[1] : null;

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare a list to collect discrepancy messages
                List<string> discrepancies = new List<string>();

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    int totalWordArt = 0;
                    int lockedWordArt = 0;

                    // Examine each shape in the worksheet
                    foreach (Shape shape in sheet.Shapes)
                    {
                        // Identify WordArt shapes (IsWordArt is true only for legacy xls WordArt)
                        // For newer formats, AddWordArt also creates a Shape that reports IsWordArt == true.
                        if (shape.IsWordArt)
                        {
                            totalWordArt++;

                            // Determine if the shape is locked for selection.
                            // ShapeLockType.Selection indicates whether the shape can be selected when the sheet is protected.
                            bool isLocked = shape.GetLockedProperty(ShapeLockType.Selection);
                            if (isLocked)
                            {
                                lockedWordArt++;
                            }
                        }
                    }

                    // Validate the condition: exactly one locked WordArt watermark per worksheet
                    if (totalWordArt != 1 || lockedWordArt != 1)
                    {
                        string message = $"Worksheet \"{sheet.Name}\": Total WordArt = {totalWordArt}, Locked WordArt = {lockedWordArt}. Expected exactly one locked WordArt.";
                        discrepancies.Add(message);
                        Console.WriteLine(message);
                    }
                    else
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" passes validation (one locked WordArt found).");
                    }
                }

                // If a report file path was supplied, write the discrepancies to the file
                if (!string.IsNullOrWhiteSpace(reportPath))
                {
                    System.IO.File.WriteAllLines(reportPath, discrepancies);
                    Console.WriteLine($"Discrepancy report written to: {reportPath}");
                }
                else if (discrepancies.Count == 0)
                {
                    Console.WriteLine("All worksheets contain exactly one locked WordArt watermark. No discrepancies found.");
                }
                else
                {
                    Console.WriteLine("Discrepancies were found. Review the console output above.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine($"Stack Trace: {ex.StackTrace}");
            }
        }
    }
}