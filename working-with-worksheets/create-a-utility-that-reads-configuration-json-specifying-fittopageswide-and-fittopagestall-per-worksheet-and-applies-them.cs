using System;
using System.IO;
using System.Collections.Generic;
using System.Text.Json;
using Aspose.Cells;

namespace FitToPagesUtility
{
    // Represents the configuration for a single worksheet.
    public class WorksheetFitConfig
    {
        public string Name { get; set; } = string.Empty;               // Worksheet name (case‑insensitive)
        public int FitToPagesWide { get; set; }        // Desired FitToPagesWide value (0 = disabled)
        public int FitToPagesTall { get; set; }        // Desired FitToPagesTall value (0 = disabled)
    }

    // Root object that matches the expected JSON structure.
    public class ConfigRoot
    {
        public List<WorksheetFitConfig> Worksheets { get; set; } = new();
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - path to the source Excel workbook
            // 1 - path to the JSON configuration file
            // 2 - path where the modified workbook will be saved
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: FitToPagesUtility <input.xlsx> <config.json> <output.xlsx>");
                return;
            }

            string workbookPath = args[0];
            string configPath   = args[1];
            string outputPath   = args[2];

            // Validate input files
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found: {workbookPath}");
                return;
            }

            if (!File.Exists(configPath))
            {
                Console.WriteLine($"Error: Configuration file not found: {configPath}");
                return;
            }

            // Load configuration
            ConfigRoot config;
            try
            {
                string json = File.ReadAllText(configPath);
                var options = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };
                config = JsonSerializer.Deserialize<ConfigRoot>(json, options);
                if (config?.Worksheets == null)
                {
                    Console.WriteLine("Error: Configuration JSON does not contain a valid 'Worksheets' array.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error parsing configuration JSON: {ex.Message}");
                return;
            }

            // Load workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Apply settings per worksheet
            foreach (Worksheet worksheet in workbook.Worksheets)
            {
                // Find matching config entry (by name, case‑insensitive)
                WorksheetFitConfig? match = config.Worksheets.Find(
                    w => string.Equals(w.Name, worksheet.Name, StringComparison.OrdinalIgnoreCase));

                if (match == null)
                {
                    // No configuration for this sheet – skip
                    continue;
                }

                try
                {
                    // Apply FitToPages settings
                    worksheet.PageSetup.FitToPagesWide = match.FitToPagesWide;
                    worksheet.PageSetup.FitToPagesTall = match.FitToPagesTall;

                    // When both dimensions are zero, Aspose.Cells treats it as disabled.
                    // No additional property is required; the above assignments are sufficient.

                    Console.WriteLine(
                        $"Applied FitToPages to worksheet '{worksheet.Name}': Wide={match.FitToPagesWide}, Tall={match.FitToPagesTall}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to apply settings to worksheet '{worksheet.Name}': {ex.Message}");
                }
            }

            // Save the modified workbook
            try
            {
                // Ensure the output directory exists
                string? outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}