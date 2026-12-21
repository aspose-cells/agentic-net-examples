// Title: Extract Excel cell formulas with addresses to a JSON file using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to export all worksheet formulas to JSON | extract cell address and formula from an Excel workbook using Aspose.Cells | save Excel formulas as a JSON document with sheet names in .NET | iterate through worksheets and collect formulas with Aspose.Cells API | convert Excel workbook formulas to JSON using System.Text.Json in C#
// Tags: Aspose.Cells formula extraction JSON | C# iterate cells with IsFormula | System.Text.Json workbook formula serialization | preserve worksheet names in formula export | collect cell address and formula Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace ExtractFormulasToJson
{
    // Simple DTO to hold address and formula
    // The example loads an Excel workbook with Aspose.Cells, walks through each worksheet and its populated cells, captures cells where IsFormula is true, records the cell address and raw formula in a DTO, groups the results by sheet name in a dictionary, and then serializes the dictionary to an indented JSON file using System.Text.Json.
    public class CellFormulaInfo
    {
        public string Address { get; set; }
        public string Formula { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Expect the first argument to be the path of the input workbook.
            // If not provided, show usage and exit.
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ExtractFormulasToJson <input-workbook-path> [output-json-path]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "formulas.json";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare the container: sheet name -> list of formulas
                var workbookFormulas = new Dictionary<string, List<CellFormulaInfo>>(StringComparer.OrdinalIgnoreCase);

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    string sheetName = sheet.Name;
                    var formulasInSheet = new List<CellFormulaInfo>();

                    // Iterate through all cells in the sheet
                    // Using the Cells collection enumerator is efficient because it only visits cells that have data.
                    foreach (Cell cell in sheet.Cells)
                    {
                        // Check if the cell actually contains a formula.
                        // The IsFormula property is true for cells that have a formula string (including "=" prefix).
                        if (cell.IsFormula)
                        {
                            formulasInSheet.Add(new CellFormulaInfo
                            {
                                Address = cell.Name, // e.g., "A1"
                                Formula = cell.Formula // the raw formula string, e.g., "=SUM(B2:B5)"
                            });
                        }
                    }

                    // Only add the sheet entry if we found at least one formula.
                    if (formulasInSheet.Count > 0)
                    {
                        workbookFormulas[sheetName] = formulasInSheet;
                    }
                }

                // Serialize the dictionary to JSON with indentation for readability.
                var jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true
                };
                string jsonOutput = JsonSerializer.Serialize(workbookFormulas, jsonOptions);

                // Write JSON to the output file.
                File.WriteAllText(outputPath, jsonOutput);
                Console.WriteLine($"Successfully extracted formulas to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display them.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
