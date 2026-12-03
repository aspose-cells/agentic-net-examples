// Title: Export all worksheet cell addresses and values to a JSON file using Aspose.Cells Cells enumerator in C#
// Common Searches: how to enumerate non‑null cells in an Excel workbook with Aspose.Cells C# | convert Excel cell addresses and values to JSON using Aspose.Cells | C# code to export worksheet cell data to a JSON file with System.Text.Json | retrieve A1 style cell address from Aspose.Cells while iterating cells | serialize Aspose.Cells workbook cell collection to indented JSON
// Tags: enumerate cells with Aspose.Cells API | export cell address and value to JSON C# | Aspose.Cells get cell value enumeration | serialize workbook data using System.Text.Json | iterate instantiated cells across worksheets

using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsJsonExport
{
    // The example loads an XLSX workbook with Aspose.Cells, uses the Cells collection enumerator to walk through every instantiated cell in each worksheet, builds a sheet‑prefixed A1 address, captures the cell's raw Value, adds these pairs to a List<CellInfo>, and then writes the list as indented JSON using System.Text.Json.
    class Program
    {
        // Simple DTO to hold cell address and its value
        public class CellInfo
        {
            public string Address { get; set; }
            public object Value { get; set; }
        }

        static void Main(string[] args)
        {
            // Determine input file path
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = "output.json";

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // List to hold all cell information across all worksheets
                List<CellInfo> allCells = new List<CellInfo>();

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Obtain the Cells collection
                    Cells cells = sheet.Cells;

                    // Get the enumerator for the Cells collection
                    IEnumerator enumerator = cells.GetEnumerator();

                    // Enumerate all cells that have been instantiated (non‑null)
                    while (enumerator.MoveNext())
                    {
                        // The enumerator returns objects of type Cell
                        Cell cell = enumerator.Current as Cell;
                        if (cell == null)
                            continue; // safety check

                        // Build the address in A1 style (including sheet name for uniqueness)
                        string address = $"{sheet.Name}!{cell.Name}";

                        // Retrieve the cell value. Use the .Value property which returns the underlying object.
                        object value = cell.Value;

                        // Add to the list
                        allCells.Add(new CellInfo
                        {
                            Address = address,
                            Value = value
                        });
                    }
                }

                // Serialize the list to JSON with indented formatting
                JsonSerializerOptions options = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    // Handle numbers, dates, etc. by preserving their original types
                    Converters = { new System.Text.Json.Serialization.JsonStringEnumConverter() }
                };

                string json = JsonSerializer.Serialize(allCells, options);

                // Write JSON to output file
                File.WriteAllText(outputPath, json);
                Console.WriteLine($"Successfully exported {allCells.Count} cells to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
