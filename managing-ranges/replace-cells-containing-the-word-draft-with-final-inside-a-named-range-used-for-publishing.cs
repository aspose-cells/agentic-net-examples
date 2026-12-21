// Title: C# example to replace "Draft" with "Final" in a named range of an Excel workbook using Aspose.Cells
// Common Searches: how to replace a specific word in a named range with Aspose.Cells C# | Aspose.Cells replace text in Excel named range programmatically | C# bulk replace "Draft" with "Final" in Excel using Aspose.Cells | update cells containing a keyword inside a named range with Aspose.Cells .NET | replace string in Excel range defined by a name using Aspose.Cells API
// Tags: replace string in named range Aspose.Cells | Aspose.Cells bulk text replacement in Excel | C# update cells by keyword Aspose.Cells | named range manipulation Aspose.Cells .NET | find and replace within Excel range using Aspose.Cells | Aspose.Cells cell value modification by text

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range; // Alias to avoid conflict with System.Range

namespace ReplaceDraftWithFinal
{
    // The sample loads an Excel workbook, locates the specified named range, iterates through each cell in that range, replaces any occurrence of the word "Draft" with "Final", and saves the updated file. It includes validation for input files, named‑range existence, and error handling, demonstrating how to perform bulk text replacement within a named range using Aspose.Cells for .NET.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the source Excel file (e.g., "input.xlsx").
        /// args[1] - Name of the named range to process (e.g., "PublishRange").
        /// args[2] - Path for the output Excel file (e.g., "output.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: ReplaceDraftWithFinal <inputFile> <namedRange> <outputFile>");
                return;
            }

            string inputPath = args[0];
            string rangeName = args[1];
            string outputPath = args[2];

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
            catch (Exception dirEx)
            {
                Console.WriteLine($"Error creating output directory: {dirEx.Message}");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // Retrieve the named range object
                    Name namedRange = workbook.Worksheets.Names[rangeName];
                    if (namedRange == null)
                    {
                        Console.WriteLine($"Error: Named range \"{rangeName}\" not found in the workbook.");
                        return;
                    }

                    // Resolve the range reference (e.g., =Sheet1!$A$1:$C$10)
                    string refersTo = namedRange.RefersTo;
                    if (string.IsNullOrWhiteSpace(refersTo))
                    {
                        Console.WriteLine($"Error: Named range \"{rangeName}\" does not have a valid reference.");
                        return;
                    }

                    // Remove leading '=' if present
                    string cleanReference = refersTo.TrimStart('=');
                    AsposeRange range = workbook.Worksheets.GetRangeByName(cleanReference);
                    if (range == null)
                    {
                        // Fallback: parse sheet name and address manually
                        int exclPos = cleanReference.IndexOf('!');
                        if (exclPos < 0)
                        {
                            Console.WriteLine($"Error: Unable to parse the reference \"{refersTo}\".");
                            return;
                        }

                        string sheetName = cleanReference.Substring(0, exclPos);
                        string address = cleanReference.Substring(exclPos + 1);
                        Worksheet ws = workbook.Worksheets[sheetName];
                        if (ws == null)
                        {
                            Console.WriteLine($"Error: Worksheet \"{sheetName}\" referenced by the named range does not exist.");
                            return;
                        }

                        range = ws.Cells.CreateRange(address);
                    }

                    // Iterate through each cell in the range and replace "Draft" with "Final"
                    for (int row = 0; row < range.RowCount; row++)
                    {
                        for (int col = 0; col < range.ColumnCount; col++)
                        {
                            Cell cell = range[row, col];
                            if (cell.Type == CellValueType.IsString)
                            {
                                string original = cell.StringValue;
                                if (!string.IsNullOrEmpty(original) && original.Contains("Draft"))
                                {
                                    string updated = original.Replace("Draft", "Final");
                                    cell.PutValue(updated);
                                }
                            }
                        }
                    }

                    // Save the modified workbook
                    workbook.Save(outputPath);
                    Console.WriteLine($"Successfully processed. Output saved to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
