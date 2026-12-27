using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace WorksheetPaperSizeMapper
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   1. Path to the source Excel workbook (e.g., input.xlsx)
        ///   2. Path to the JSON configuration file (e.g., paperSizeConfig.json)
        ///   3. Path for the output workbook (e.g., output.xlsx)
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: WorksheetPaperSizeMapper <inputWorkbook> <configJson> <outputWorkbook>");
                return;
            }

            string inputWorkbookPath = args[0];
            string configJsonPath = args[1];
            string outputWorkbookPath = args[2];

            // Validate input workbook
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Input workbook not found at '{inputWorkbookPath}'.");
                return;
            }

            // Validate configuration file
            if (!File.Exists(configJsonPath))
            {
                Console.WriteLine($"Error: Configuration file not found at '{configJsonPath}'.");
                return;
            }

            // Load configuration
            Dictionary<string, string> sheetToPaperSizeMap;
            try
            {
                string jsonContent = File.ReadAllText(configJsonPath);
                sheetToPaperSizeMap = JsonSerializer.Deserialize<Dictionary<string, string>>(jsonContent);
                if (sheetToPaperSizeMap == null)
                {
                    Console.WriteLine("Error: Configuration file is empty or not a valid JSON object.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reading configuration file: {ex.Message}");
                return;
            }

            // Load workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputWorkbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // Process each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                string sheetName = sheet.Name;
                if (sheetToPaperSizeMap.TryGetValue(sheetName, out string paperSizeString))
                {
                    // Try to parse the paper size string to PaperSizeType enum
                    if (Enum.TryParse<PaperSizeType>(paperSizeString, ignoreCase: true, out PaperSizeType paperSize))
                    {
                        try
                        {
                            sheet.PageSetup.PaperSize = paperSize;
                            Console.WriteLine($"Set paper size of worksheet '{sheetName}' to {paperSize}.");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to set paper size for worksheet '{sheetName}': {ex.Message}");
                        }
                    }
                    else
                    {
                        Console.WriteLine($"Warning: Invalid paper size value '{paperSizeString}' for worksheet '{sheetName}'. Skipping.");
                    }
                }
                else
                {
                    Console.WriteLine($"No mapping found for worksheet '{sheetName}'. Leaving default paper size.");
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputWorkbookPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}