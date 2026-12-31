using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace NamedRangeCleaner
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects at least one argument: the path to the input workbook.
        /// Optionally a second argument can be supplied for the output path. If omitted,
        /// the input file will be overwritten with the cleaned version.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: NamedRangeCleaner <input.xlsx> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : inputPath;

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                WorksheetCollection worksheets = workbook.Worksheets;

                // Retrieve all defined named ranges
                AsposeRange[] namedRanges = worksheets.GetNamedRanges();

                if (namedRanges == null || namedRanges.Length == 0)
                {
                    Console.WriteLine("No named ranges found in the workbook.");
                }
                else
                {
                    // Collect names of ranges that reference missing worksheets
                    List<string> rangesToDelete = new List<string>();

                    foreach (AsposeRange range in namedRanges)
                    {
                        // The RefersTo string looks like "=Sheet1!$A$1:$B$2" or "='Sheet 1'!$A$1"
                        string? refersTo = range.RefersTo?.Trim();

                        if (string.IsNullOrEmpty(refersTo))
                            continue; // skip malformed entries

                        // Remove leading '=' if present
                        if (refersTo.StartsWith("="))
                            refersTo = refersTo.Substring(1);

                        // Split on '!' to separate sheet name from cell address
                        int exclPos = refersTo.IndexOf('!');
                        if (exclPos <= 0)
                            continue; // cannot determine sheet name, skip

                        string sheetNamePart = refersTo.Substring(0, exclPos).Trim();

                        // Sheet names may be quoted with single quotes if they contain spaces or special chars
                        if (sheetNamePart.StartsWith("'") && sheetNamePart.EndsWith("'") && sheetNamePart.Length > 2)
                        {
                            sheetNamePart = sheetNamePart.Substring(1, sheetNamePart.Length - 2);
                        }

                        // Check if the worksheet exists
                        Worksheet? sheet = null;
                        try
                        {
                            sheet = worksheets[sheetNamePart];
                        }
                        catch
                        {
                            // Indexer may throw if name not found; treat as missing
                            sheet = null;
                        }

                        if (sheet == null)
                        {
                            Console.WriteLine($"Named range \"{range.Name}\" references missing worksheet \"{sheetNamePart}\". Marked for removal.");
                            rangesToDelete.Add(range.Name);
                        }
                    }

                    // Remove the identified named ranges using the Names collection
                    NameCollection names = worksheets.Names;
                    foreach (string rangeName in rangesToDelete)
                    {
                        try
                        {
                            if (names != null && names[rangeName] != null)
                            {
                                names.Remove(rangeName);
                                Console.WriteLine($"Removed named range \"{rangeName}\".");
                            }
                            else
                            {
                                Console.WriteLine($"Named range \"{rangeName}\" not found in Names collection.");
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to remove named range \"{rangeName}\": {ex.Message}");
                        }
                    }

                    Console.WriteLine($"Total named ranges removed: {rangesToDelete.Count}");
                }

                // Save the cleaned workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}