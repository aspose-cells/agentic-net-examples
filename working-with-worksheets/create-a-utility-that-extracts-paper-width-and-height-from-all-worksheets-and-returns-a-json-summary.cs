using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace PaperSizeExtractor
{
    // Simple DTO for JSON serialization
    public class WorksheetPaperInfo
    {
        public string WorksheetName { get; set; }
        public double PaperWidth { get; set; }   // in points
        public double PaperHeight { get; set; }  // in points
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: PaperSizeExtractor <excel-file-path> [output-json-path]");
                return;
            }

            string excelPath = args[0];
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: File not found - {excelPath}");
                return;
            }

            // Determine output path
            string jsonOutputPath;
            if (args.Length >= 2)
            {
                jsonOutputPath = args[1];
            }
            else
            {
                jsonOutputPath = Path.ChangeExtension(excelPath, ".json");
            }

            try
            {
                // Load workbook
                Workbook workbook = new Workbook(excelPath);

                // Prepare collection for results
                List<WorksheetPaperInfo> summary = new List<WorksheetPaperInfo>();

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Access PageSetup for each worksheet
                    PageSetup setup = sheet.PageSetup;

                    // PaperWidth and PaperHeight are expressed in points (1 point = 1/72 inch)
                    double width = setup.PaperWidth;
                    double height = setup.PaperHeight;

                    summary.Add(new WorksheetPaperInfo
                    {
                        WorksheetName = sheet.Name,
                        PaperWidth = width,
                        PaperHeight = height
                    });
                }

                // Serialize to JSON with indentation for readability
                var jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true
                };
                string json = JsonSerializer.Serialize(summary, jsonOptions);

                // Write JSON to file
                File.WriteAllText(jsonOutputPath, json);
                Console.WriteLine($"Paper size summary written to: {jsonOutputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}