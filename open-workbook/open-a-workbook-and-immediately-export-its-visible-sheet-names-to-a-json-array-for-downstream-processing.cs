// Title: Export visible worksheet names from an Excel file to a JSON array using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells get names of visible worksheets and save as JSON file | How to export only visible sheet names from an Excel workbook to JSON with Aspose.Cells | Aspose.Cells filter worksheets by visibility and serialize to JSON in .NET | Write visible Excel sheet list to JSON using Aspose.Cells C# console app | Export visible worksheet names to JSON array with Aspose.Cells library
// Tags: Aspose.Cells visible sheet name extraction | C# workbook worksheet visibility filter | JSON serialization of sheet names .NET | export visible worksheets as JSON Aspose.Cells | list visible Excel worksheets programmatically

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using Aspose.Cells;

namespace ExportVisibleSheetNames
{
    // The example loads an Excel workbook with Aspose.Cells, iterates through all worksheets, collects the names of those marked as visible, serializes the list into an indented JSON array, and writes the output to a file. It includes command‑line path handling, file existence checks, and error reporting.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output paths
            string inputPath;
            string outputPath;

            if (args.Length >= 1 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                // Default input file name (must exist in the working directory)
                inputPath = "input.xlsx";
            }

            if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
            {
                outputPath = args[1];
            }
            else
            {
                // Default output file name
                outputPath = "visibleSheets.json";
            }

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Collect names of visible worksheets
                List<string> visibleSheetNames = new List<string>();
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    if (sheet.IsVisible)
                    {
                        visibleSheetNames.Add(sheet.Name);
                    }
                }

                // Serialize the list to a JSON array
                string json = JsonSerializer.Serialize(visibleSheetNames, new JsonSerializerOptions
                {
                    WriteIndented = true
                });

                // Write JSON to the output file
                File.WriteAllText(outputPath, json);

                Console.WriteLine($"Successfully exported {visibleSheetNames.Count} visible sheet name(s) to \"{outputPath}\".");
                Console.WriteLine(json);
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
