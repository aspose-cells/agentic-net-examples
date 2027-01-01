// Title: Extract formulas from every worksheet in an Excel workbook and store them in a dictionary keyed by sheet name and cell address using Aspose.Cells for .NET
// Common Searches: c# Aspose.Cells extract all formulas from workbook with sheet name as key | how to enumerate cells that contain formulas using Aspose.Cells .NET | save extracted Excel formulas to a text file with Aspose.Cells | retrieve formula strings from each worksheet in C# using Aspose.Cells | dictionary of cell formulas Aspose.Cells workbook iteration
// Tags: Aspose.Cells extract workbook formulas | IsFormula property enumeration | C# dictionary of cell formulas | export formulas to txt file | load Excel file Aspose.Cells .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ExtractFormulasDemo
{
    // The example loads an Excel workbook with Aspose.Cells, iterates through all worksheets and their cells, checks each cell's IsFormula flag, and adds the formula to a case‑insensitive Dictionary where the key combines the sheet name and cell address (e.g., "Sheet1!A1"). It then prints the total count, displays each key‑value pair, and writes the results to a ".formulas.txt" file.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line argument: path to the Excel file to process.
        /// If omitted, the program looks for "input.xlsx" in the current directory.
        /// </param>
        static void Main(string[] args)
        {
            // Determine the workbook file to load.
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: File not found – \"{workbookPath}\"");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Dictionary to hold formulas: key = "SheetName!CellAddress", value = formula string.
                Dictionary<string, string> formulaDictionary = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Enumerate all cells that contain data (including formulas).
                    foreach (Cell cell in cells)
                    {
                        // Check if the cell actually contains a formula.
                        if (cell.IsFormula)
                        {
                            // Build a unique key that includes the sheet name.
                            string fullAddress = $"{sheet.Name}!{cell.Name}";
                            formulaDictionary[fullAddress] = cell.Formula;
                        }
                    }
                }

                // Output the collected formulas.
                Console.WriteLine($"Extracted {formulaDictionary.Count} formula(s) from \"{Path.GetFileName(workbookPath)}\":");
                foreach (KeyValuePair<string, string> kvp in formulaDictionary)
                {
                    Console.WriteLine($"{kvp.Key} => {kvp.Value}");
                }

                // Optional: write the dictionary to a text file for further processing.
                string outputPath = Path.ChangeExtension(workbookPath, ".formulas.txt");
                using (StreamWriter writer = new StreamWriter(outputPath))
                {
                    foreach (KeyValuePair<string, string> kvp in formulaDictionary)
                    {
                        writer.WriteLine($"{kvp.Key}\t{kvp.Value}");
                    }
                }

                Console.WriteLine($"Formulas have also been saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}
