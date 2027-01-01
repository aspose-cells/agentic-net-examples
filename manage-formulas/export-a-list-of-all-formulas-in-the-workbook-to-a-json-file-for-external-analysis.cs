using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using System.Text.Json;

namespace ExportFormulasToJson
{
    // Simple DTO to hold formula information
    public class FormulaInfo
    {
        public string Sheet { get; set; }
        public string Address { get; set; }
        public string Formula { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input workbook path and output json path
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: ExportFormulasToJson <inputWorkbookPath> <outputJsonPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    List<FormulaInfo> formulas = new List<FormulaInfo>();

                    // Iterate through each worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Cells cells = sheet.Cells;

                        // Iterate through each cell in the worksheet
                        foreach (Cell cell in cells)
                        {
                            // Cell.Formula returns an empty string if the cell does not contain a formula
                            if (!string.IsNullOrEmpty(cell.Formula))
                            {
                                formulas.Add(new FormulaInfo
                                {
                                    Sheet = sheet.Name,
                                    Address = cell.Name, // e.g., "A1"
                                    Formula = cell.Formula
                                });
                            }
                        }
                    }

                    // Serialize the list to JSON with indentation for readability
                    JsonSerializerOptions jsonOptions = new JsonSerializerOptions
                    {
                        WriteIndented = true
                    };
                    string json = JsonSerializer.Serialize(formulas, jsonOptions);

                    // Ensure the directory for the output file exists
                    string outputDir = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Write JSON to the output file
                    File.WriteAllText(outputPath, json);
                    Console.WriteLine($"Successfully exported {formulas.Count} formulas to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}