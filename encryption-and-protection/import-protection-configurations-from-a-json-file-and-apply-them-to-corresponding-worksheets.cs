// Title: Import worksheet protection settings from JSON and apply them to Excel worksheets with Aspose.Cells for .NET
// Common Searches: c# read worksheet protection configuration from json and protect sheets using Aspose.Cells | apply multiple worksheet protection options from a json file in Aspose.Cells .NET | set worksheet protection flags and password programmatically with Aspose.Cells and json | load json protection settings and protect specific worksheets in an Excel file using Aspose.Cells | Aspose.Cells protect worksheets based on json configuration example
// Tags: json worksheet protection import Aspose.Cells | apply protection flags to Excel worksheets C# | protect worksheets with password using Aspose.Cells | deserialize protection configuration .NET | set AllowDeletingRow AllowFormattingCell Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace AsposeCellsProtectionImport
{
    // Represents the protection settings for a single worksheet.
    // The sample reads an Excel workbook and a JSON file containing a list of worksheet protection configurations, matches each configuration to a worksheet by name or index, sets the corresponding Aspose.Cells Protection properties (including nullable boolean flags), optionally applies a password, and saves the protected workbook to the specified output path.
    public class WorksheetProtectionConfig
    {
        public string WorksheetName { get; set; }

        // Boolean protection options – match the properties of Aspose.Cells.Protection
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

        // Password (optional)
        public string Password { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsProtectionImport <inputWorkbookPath> <protectionConfigJsonPath> <outputWorkbookPath>");
                return;
            }

            string workbookPath = args[0];
            string jsonConfigPath = args[1];
            string outputPath = args[2];

            // Verify files exist
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(jsonConfigPath))
            {
                Console.WriteLine($"Error: JSON configuration file not found at '{jsonConfigPath}'.");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Read and deserialize JSON configuration
            List<WorksheetProtectionConfig> configs;
            try
            {
                string jsonContent = File.ReadAllText(jsonConfigPath);
                var options = new JsonSerializerOptions
                {
                    PropertyNameCaseInsensitive = true
                };
                configs = JsonSerializer.Deserialize<List<WorksheetProtectionConfig>>(jsonContent, options);
                if (configs == null)
                {
                    Console.WriteLine("Error: JSON deserialization returned null.");
                    return;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read or parse JSON configuration: {ex.Message}");
                return;
            }

            // Apply protection settings to each worksheet as specified
            foreach (var cfg in configs)
            {
                if (string.IsNullOrWhiteSpace(cfg.WorksheetName))
                {
                    Console.WriteLine("Skipping a configuration entry with empty WorksheetName.");
                    continue;
                }

                Worksheet sheet = null;
                try
                {
                    sheet = workbook.Worksheets[cfg.WorksheetName];
                }
                catch (Exception)
                {
                    // Worksheet not found – try by index if name is numeric
                    int index;
                    if (int.TryParse(cfg.WorksheetName, out index) && index >= 0 && index < workbook.Worksheets.Count)
                    {
                        sheet = workbook.Worksheets[index];
                    }
                }

                if (sheet == null)
                {
                    Console.WriteLine($"Warning: Worksheet '{cfg.WorksheetName}' not found. Skipping.");
                    continue;
                }

                // Access the Protection object
                Protection protection = sheet.Protection;

                // Helper to assign nullable booleans
                void SetIfHasValue(bool? source, Action<bool> setter)
                {
                    if (source.HasValue)
                        setter(source.Value);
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

                // Apply protection. Use ProtectionType.All to respect all flags set above.
                // If a password is supplied, protect with it; otherwise protect without password.
                try
                {
                    if (!string.IsNullOrEmpty(cfg.Password))
                    {
                        sheet.Protect(ProtectionType.All, cfg.Password, null);
                    }
                    else
                    {
                        sheet.Protect(ProtectionType.All);
                    }
                    Console.WriteLine($"Applied protection to worksheet '{sheet.Name}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to protect worksheet '{sheet.Name}': {ex.Message}");
                }
            }

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
