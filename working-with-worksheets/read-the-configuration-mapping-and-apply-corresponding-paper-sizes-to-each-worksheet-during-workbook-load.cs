using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace ApplyPaperSizeFromConfig
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   1. Path to the configuration JSON file.
        ///   2. Path to the source workbook (XLSX, XLS, etc.).
        ///   3. Path where the modified workbook will be saved.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: ApplyPaperSizeFromConfig <config.json> <inputWorkbook> <outputWorkbook>");
                return;
            }

            string configPath = args[0];
            string inputWorkbookPath = args[1];
            string outputWorkbookPath = args[2];

            try
            {
                // Validate files
                if (!File.Exists(configPath))
                    throw new FileNotFoundException($"Configuration file not found: {configPath}");
                if (!File.Exists(inputWorkbookPath))
                    throw new FileNotFoundException($"Input workbook not found: {inputWorkbookPath}");

                // Load configuration mapping (worksheet name -> paper size name)
                Dictionary<string, string> paperSizeMap = LoadConfiguration(configPath);

                // Load the workbook
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Apply paper sizes according to the mapping
                ApplyPaperSizes(workbook, paperSizeMap);

                // Save the modified workbook
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Reads a JSON configuration file and returns a dictionary mapping worksheet names to paper size strings.
        /// Example JSON:
        /// {
        ///   "Sheet1": "PaperA4",
        ///   "Report": "PaperLetter"
        /// }
        /// </summary>
        private static Dictionary<string, string> LoadConfiguration(string configFilePath)
        {
            string jsonContent = File.ReadAllText(configFilePath);
            var options = new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true
            };
            var map = JsonSerializer.Deserialize<Dictionary<string, string>>(jsonContent, options);
            if (map == null)
                throw new InvalidDataException("Configuration file is empty or not a valid JSON dictionary.");
            return map;
        }

        /// <summary>
        /// Iterates through all worksheets in the workbook and sets the PageSetup.PaperSize
        /// based on the provided mapping. If a worksheet name is not present in the mapping,
        /// its paper size remains unchanged.
        /// </summary>
        private static void ApplyPaperSizes(Workbook workbook, Dictionary<string, string> paperSizeMap)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                string sheetName = sheet.Name;
                if (paperSizeMap.TryGetValue(sheetName, out string paperSizeName))
                {
                    if (Enum.TryParse<PaperSizeType>(paperSizeName, ignoreCase: true, out PaperSizeType paperSize))
                    {
                        sheet.PageSetup.PaperSize = paperSize;
                        Console.WriteLine($"Applied paper size '{paperSize}' to worksheet '{sheetName}'.");
                    }
                    else
                    {
                        Console.WriteLine($"Warning: Invalid paper size '{paperSizeName}' for worksheet '{sheetName}'. Skipping.");
                    }
                }
                else
                {
                    Console.WriteLine($"No mapping found for worksheet '{sheetName}'. Leaving default paper size.");
                }
            }
        }
    }
}