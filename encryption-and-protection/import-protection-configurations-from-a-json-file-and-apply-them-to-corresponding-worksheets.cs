using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsProtectionImport
{
    // Represents a single worksheet protection configuration read from JSON.
    public class ProtectionConfig
    {
        public string WorksheetName { get; set; }
        public string Password { get; set; }

        public bool? AllowDeletingColumn { get; set; }
        public bool? AllowDeletingRow { get; set; }
        public bool? AllowFiltering { get; set; }
        public bool? AllowFormattingCell { get; set; }
        public bool? AllowFormattingColumn { get; set; }
        public bool? AllowFormattingRow { get; set; }
        public bool? AllowInsertingColumn { get; set; }
        public bool? AllowInsertingHyperlink { get; set; }
        public bool? AllowInsertingRow { get; set; }
        public bool? AllowSelectingLockedCell { get; set; }
        public bool? AllowSelectingUnlockedCell { get; set; }
        public bool? AllowSorting { get; set; }
        public bool? AllowUsingPivotTable { get; set; }
        public bool? AllowEditingContent { get; set; }
        public bool? AllowEditingObject { get; set; }
        public bool? AllowEditingScenario { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 1. Path to the Excel workbook (input file). If the file does not exist, a new workbook will be created.
            // 2. Path to the JSON configuration file.
            // 3. Path where the protected workbook will be saved.
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: AsposeCellsProtectionImport <excelFilePath> <jsonConfigPath> <outputFilePath>");
                return;
            }

            string excelPath = args[0];
            string jsonPath = args[1];
            string outputPath = args[2];

            try
            {
                // ------------------------------------------------------------
                // 1. Load or create the workbook.
                // ------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(excelPath))
                {
                    workbook = new Workbook(excelPath);
                    Console.WriteLine($"Loaded workbook from '{excelPath}'.");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine($"Excel file not found. Created a new workbook.");
                }

                // ------------------------------------------------------------
                // 2. Read and deserialize the JSON configuration.
                // ------------------------------------------------------------
                if (!File.Exists(jsonPath))
                {
                    Console.WriteLine($"JSON configuration file not found: {jsonPath}");
                    return;
                }

                string jsonContent = File.ReadAllText(jsonPath);
                List<ProtectionConfig> configs = JsonSerializer.Deserialize<List<ProtectionConfig>>(jsonContent, new JsonSerializerOptions
                {
                    PropertyNameCaseInsensitive = true
                });

                if (configs == null || configs.Count == 0)
                {
                    Console.WriteLine("No protection configurations found in the JSON file.");
                    return;
                }

                // ------------------------------------------------------------
                // 3. Apply each configuration to its worksheet.
                // ------------------------------------------------------------
                foreach (var cfg in configs)
                {
                    if (string.IsNullOrWhiteSpace(cfg.WorksheetName))
                    {
                        Console.WriteLine("Skipping a configuration entry with empty WorksheetName.");
                        continue;
                    }

                    // Retrieve existing worksheet by name; if not present, create a new one.
                    Worksheet sheet = null;
                    try
                    {
                        sheet = workbook.Worksheets[cfg.WorksheetName];
                    }
                    catch
                    {
                        // Ignored – will be handled below.
                    }

                    if (sheet == null)
                    {
                        int newIdx = workbook.Worksheets.Add();
                        sheet = workbook.Worksheets[newIdx];
                        sheet.Name = cfg.WorksheetName;
                        Console.WriteLine($"Created new worksheet '{cfg.WorksheetName}'.");
                    }
                    else
                    {
                        Console.WriteLine($"Applying protection to existing worksheet '{cfg.WorksheetName}'.");
                    }

                    // Access the Protection object.
                    Protection protection = sheet.Protection;

                    // Helper to assign nullable booleans.
                    void SetIfHasValue(bool? source, Action<bool> setter)
                    {
                        if (source.HasValue) setter(source.Value);
                    }

                    SetIfHasValue(cfg.AllowDeletingColumn, v => protection.AllowDeletingColumn = v);
                    SetIfHasValue(cfg.AllowDeletingRow, v => protection.AllowDeletingRow = v);
                    SetIfHasValue(cfg.AllowFiltering, v => protection.AllowFiltering = v);
                    SetIfHasValue(cfg.AllowFormattingCell, v => protection.AllowFormattingCell = v);
                    SetIfHasValue(cfg.AllowFormattingColumn, v => protection.AllowFormattingColumn = v);
                    SetIfHasValue(cfg.AllowFormattingRow, v => protection.AllowFormattingRow = v);
                    SetIfHasValue(cfg.AllowInsertingColumn, v => protection.AllowInsertingColumn = v);
                    SetIfHasValue(cfg.AllowInsertingHyperlink, v => protection.AllowInsertingHyperlink = v);
                    SetIfHasValue(cfg.AllowInsertingRow, v => protection.AllowInsertingRow = v);
                    SetIfHasValue(cfg.AllowSelectingLockedCell, v => protection.AllowSelectingLockedCell = v);
                    SetIfHasValue(cfg.AllowSelectingUnlockedCell, v => protection.AllowSelectingUnlockedCell = v);
                    SetIfHasValue(cfg.AllowSorting, v => protection.AllowSorting = v);
                    SetIfHasValue(cfg.AllowUsingPivotTable, v => protection.AllowUsingPivotTable = v);
                    SetIfHasValue(cfg.AllowEditingContent, v => protection.AllowEditingContent = v);
                    SetIfHasValue(cfg.AllowEditingObject, v => protection.AllowEditingObject = v);
                    SetIfHasValue(cfg.AllowEditingScenario, v => protection.AllowEditingScenario = v);

                    // Apply protection. If a password is supplied, use it; otherwise protect without password.
                    if (!string.IsNullOrEmpty(cfg.Password))
                    {
                        sheet.Protect(ProtectionType.All, cfg.Password, null);
                        Console.WriteLine($"Worksheet '{cfg.WorksheetName}' protected with password.");
                    }
                    else
                    {
                        sheet.Protect(ProtectionType.All);
                        Console.WriteLine($"Worksheet '{cfg.WorksheetName}' protected without password.");
                    }
                }

                // ------------------------------------------------------------
                // 4. Save the workbook.
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Protected workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}