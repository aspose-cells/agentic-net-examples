using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace ExtractArrayFormulas
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input workbook path – can be passed as first argument or defaults to "input.xlsx"
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            // Output JSON file path
            string outputPath = "array_formulas.json";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Set to hold unique array formula strings (case‑insensitive)
                HashSet<string> arrayFormulas = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid scanning the entire sheet
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Check if the cell is part of an array formula
                            if (cell.IsArrayFormula)
                            {
                                // The first cell of the array holds the full formula (including braces)
                                string formula = cell.Formula;

                                if (!string.IsNullOrEmpty(formula))
                                {
                                    // Remove surrounding braces if present
                                    string cleaned = formula.Trim();
                                    if (cleaned.StartsWith("{") && cleaned.EndsWith("}"))
                                    {
                                        cleaned = cleaned.Substring(1, cleaned.Length - 2);
                                    }
                                    arrayFormulas.Add(cleaned);
                                }
                            }
                        }
                    }
                }

                // Convert the set to a list for deterministic ordering
                List<string> formulaList = new List<string>(arrayFormulas);
                formulaList.Sort(StringComparer.OrdinalIgnoreCase);

                // Serialize to JSON array
                string json = JsonSerializer.Serialize(formulaList, new JsonSerializerOptions { WriteIndented = true });

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Write to output file
                File.WriteAllText(outputPath, json);

                Console.WriteLine($"Successfully extracted {formulaList.Count} array formula(s).");
                Console.WriteLine($"JSON saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}