// Title: Convert locale-specific numeric strings to numbers in an Excel range using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert string cells to double using French culture | parse numeric strings with comma decimal separator in an Excel range using Aspose.Cells | replace string values with numeric values in a specific cell range based on CultureInfo | how to apply CultureInfo for decimal parsing in Aspose.Cells worksheets | process range A1:C10 converting localized numeric strings to numbers in .NET
// Tags: culture-specific numeric conversion Aspose.Cells | string-to-double parsing with CultureInfo .NET | Excel range cell value replacement Aspose.Cells | localized decimal separator handling .NET | range address creation Aspose.Cells API

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace NumericStringCultureConversion
{
    // A C# console app that loads an Excel workbook with Aspose.Cells, creates a user‑specified range, iterates through each cell, parses string values as doubles using a provided CultureInfo (e.g., fr-FR), replaces successfully parsed strings with numeric values, logs warnings for unparseable entries, and saves the updated workbook to a designated output path while handling file and argument errors.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length != 4)
                {
                    Console.WriteLine("Usage: NumericStringCultureConversion <inputFile> <outputFile> <cultureName> <rangeAddress>");
                    Console.WriteLine("Example: NumericStringCultureConversion input.xlsx output.xlsx fr-FR A1:C10");
                    return;
                }

                string inputPath = args[0];
                string outputPath = args[1];
                string cultureName = args[2];
                string rangeAddress = args[3];

                // Verify input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Ensure output directory exists
                try
                {
                    string outputDir = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error creating output directory: {ex.Message}");
                    return;
                }

                // Create CultureInfo
                CultureInfo cultureInfo;
                try
                {
                    cultureInfo = new CultureInfo(cultureName);
                }
                catch (CultureNotFoundException)
                {
                    Console.WriteLine($"Error: Culture \"{cultureName}\" is not recognized.");
                    return;
                }

                // Load workbook
                Workbook workbook;
                try
                {
                    workbook = new Workbook(inputPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading workbook: {ex.Message}");
                    return;
                }

                Worksheet worksheet = workbook.Worksheets[0]; // using the first worksheet

                // Create a range from the address
                AsposeRange range;
                try
                {
                    range = worksheet.Cells.CreateRange(rangeAddress);
                }
                catch (Exception)
                {
                    Console.WriteLine($"Error: Unable to parse range address \"{rangeAddress}\".");
                    return;
                }

                int startRow = range.FirstRow;
                int endRow = startRow + range.RowCount - 1;
                int startCol = range.FirstColumn;
                int endCol = startCol + range.ColumnCount - 1;

                Console.WriteLine($"Processing range {rangeAddress} using culture \"{cultureInfo.Name}\"...");

                // Iterate through each cell in the specified range
                for (int row = startRow; row <= endRow; row++)
                {
                    for (int col = startCol; col <= endCol; col++)
                    {
                        try
                        {
                            Cell cell = worksheet.Cells[row, col];

                            // Process only string cells
                            if (cell.Type == CellValueType.IsString)
                            {
                                string rawText = cell.StringValue.Trim();

                                // Attempt to parse using the specified culture
                                if (double.TryParse(rawText, NumberStyles.Any, cultureInfo, out double numericValue))
                                {
                                    // Replace string with numeric value
                                    cell.PutValue(numericValue);
                                    Console.WriteLine($"Converted \"{rawText}\" at {cell.Name} to {numericValue}.");
                                }
                                else
                                {
                                    // Parsing failed – report but continue
                                    Console.WriteLine($"Warning: Could not parse \"{rawText}\" at {cell.Name} using culture \"{cultureInfo.Name}\".");
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error processing cell at row {row + 1}, column {col + 1}: {ex.Message}");
                        }
                    }
                }

                // Save the modified workbook
                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions and display details
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
