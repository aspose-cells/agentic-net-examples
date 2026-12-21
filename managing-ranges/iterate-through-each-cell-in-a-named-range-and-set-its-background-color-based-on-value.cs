// Title: Color cells in a named range based on their values with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set background color of cells in a named range based on numeric value | How to apply conditional formatting to a named range using Aspose.Cells .NET | Iterate over cells returned by GetRangeByName and change style in Aspose.Cells | Example of coloring positive, negative and text cells in an Excel named range with Aspose.Cells | Programmatically format cells in a specific range of an XLSX file using Aspose.Cells C#
// Tags: Aspose.Cells GetRangeByName cell styling | C# conditional cell background color Excel | named range iteration Aspose.Cells .NET | apply solid fill pattern to Excel cells C# | color cells based on numeric value Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace NamedRangeColoring
{
    // The sample loads an XLSX workbook, retrieves a named range via GetRangeByName, loops through each cell, selects a background color (light green for positive numbers, light coral for negatives, light yellow for zero, light blue for non‑empty strings, light gray otherwise), applies a solid fill style, and saves the updated file. It includes argument validation, error handling for missing files or ranges, and creates the output directory if needed.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: NamedRangeColoring <inputFilePath> <namedRange> <outputFilePath>");
                Console.WriteLine("Example: NamedRangeColoring data.xlsx SalesData result.xlsx");
                return;
            }

            string inputPath = args[0];
            string rangeName = args[1];
            string outputPath = args[2];

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // Retrieve the named range. Use GetRangeByName for compatibility with current API.
                Aspose.Cells.Range namedRange = workbook.Worksheets.GetRangeByName(rangeName);
                if (namedRange == null)
                {
                    Console.WriteLine($"Error: Named range \"{rangeName}\" was not found in the workbook.");
                    return;
                }

                Console.WriteLine($"Processing named range \"{rangeName}\" (Address: {namedRange.RefersTo})");

                // Iterate through each cell in the range and set background color based on its value.
                for (int row = 0; row < namedRange.RowCount; row++)
                {
                    for (int col = 0; col < namedRange.ColumnCount; col++)
                    {
                        try
                        {
                            Cell cell = namedRange[row, col];
                            Color bgColor = Color.LightGray; // Default background color.

                            if (cell.Type == CellValueType.IsNumeric)
                            {
                                double numericValue = cell.DoubleValue;
                                if (numericValue > 0)
                                    bgColor = Color.LightGreen;
                                else if (numericValue < 0)
                                    bgColor = Color.LightCoral;
                                else
                                    bgColor = Color.LightYellow;
                            }
                            else if (cell.Type == CellValueType.IsString)
                            {
                                string text = cell.StringValue?.Trim();
                                if (!string.IsNullOrEmpty(text))
                                    bgColor = Color.LightBlue;
                            }

                            // Apply the background color to the cell.
                            Style style = cell.GetStyle();
                            style.ForegroundColor = bgColor;
                            style.Pattern = BackgroundType.Solid;
                            cell.SetStyle(style);
                        }
                        catch (Exception cellEx)
                        {
                            Console.WriteLine($"Warning: Failed to process cell at ({row}, {col}) - {cellEx.Message}");
                        }
                    }
                }

                // Ensure the directory for the output file exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Successfully saved the updated workbook to \"{outputPath}\".");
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
