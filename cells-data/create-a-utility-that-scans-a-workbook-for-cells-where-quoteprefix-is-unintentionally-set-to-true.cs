// Title: C# utility to locate and optionally clear QuotePrefix flag in Excel cells using Aspose.Cells
// Common Searches: C# find cells with QuotePrefix true in an Excel file using Aspose.Cells | how to remove unwanted QuotePrefix style from an Excel workbook programmatically | Aspose.Cells scan workbook for QuotePrefix flag and reset it | detect and clear QuotePrefix property in .NET Excel processing | list cell addresses where QuotePrefix is enabled with Aspose.Cells | batch clear QuotePrefix style in Excel using C# Aspose API
// Tags: Aspose.Cells QuotePrefix detection | remove QuotePrefix flag Aspose.Cells | iterate used range cells C# | batch clear Excel cell style Aspose | save corrected workbook .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace QuotePrefixScanner
{
    // A C# console program that loads an Excel workbook with Aspose.Cells, iterates through each worksheet's used range, identifies cells whose Style.QuotePrefix property is true, logs their addresses, optionally resets the flag, and saves the corrected workbook to a specified output path.
    class Program
    {
        /// <param name="args">
        /// args[0] - path to the input workbook (required)
        /// args[1] - path to the output workbook (optional, if provided the utility will clear the flag and save)
        /// </param>
        static void Main(string[] args)
        {
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: QuotePrefixScanner <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : string.Empty;

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                List<string> cellsWithQuotePrefix = new List<string>();

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Use the used range to limit scanning
                    var usedRange = cells.MaxDisplayRange; // returns Aspose.Cells.Range
                    int startRow = usedRange.FirstRow;
                    int endRow = usedRange.FirstRow + usedRange.RowCount - 1;
                    int startCol = usedRange.FirstColumn;
                    int endCol = usedRange.FirstColumn + usedRange.ColumnCount - 1;

                    for (int row = startRow; row <= endRow; row++)
                    {
                        for (int col = startCol; col <= endCol; col++)
                        {
                            Cell cell = cells[row, col];
                            Style style = cell.GetStyle();

                            // Check the QuotePrefix flag
                            if (style.QuotePrefix)
                            {
                                string address = cell.Name; // e.g., "A1"
                                string fullAddress = $"{sheet.Name}!{address}";
                                cellsWithQuotePrefix.Add(fullAddress);
                                Console.WriteLine($"QuotePrefix TRUE detected at {fullAddress}");

                                // If an output path is supplied, clear the flag
                                if (!string.IsNullOrEmpty(outputPath))
                                {
                                    style.QuotePrefix = false;
                                    cell.SetStyle(style);
                                }
                            }
                        }
                    }
                }

                Console.WriteLine();
                Console.WriteLine($"Total cells with QuotePrefix = true: {cellsWithQuotePrefix.Count}");

                // Save corrected workbook if requested
                if (!string.IsNullOrEmpty(outputPath))
                {
                    try
                    {
                        // Ensure the output directory exists
                        string? outputDir = Path.GetDirectoryName(outputPath);
                        if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                        {
                            Directory.CreateDirectory(outputDir);
                        }

                        workbook.Save(outputPath);
                        Console.WriteLine($"Corrected workbook saved to: {outputPath}");
                    }
                    catch (Exception saveEx)
                    {
                        Console.WriteLine("Failed to save the corrected workbook:");
                        Console.WriteLine(saveEx.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
