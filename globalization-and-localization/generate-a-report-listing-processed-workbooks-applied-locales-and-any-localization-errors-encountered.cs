// Title: Generate a CSV report of Excel error cells with locale‑specific translations using Aspose.Cells for .NET
// Common Searches: how to export Excel error values to CSV with Aspose.Cells in C# | apply custom globalization settings to translate #N/A error in .xlsx using Aspose.Cells | determine workbook locale from filename and generate localization report with Aspose.Cells | scan all worksheets for error cells and write a localization CSV in .NET | example of custom SettableGlobalizationSettings for error string translation in Aspose.Cells
// Tags: custom globalization settings Aspose.Cells | CSV report of Excel error cells | locale inference from workbook filename | error string translation per locale C# | worksheet error cell scanning Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLocalizationReport
{
    // The sample program iterates through .xlsx files in a given folder, infers a locale from each workbook's filename, applies a custom SettableGlobalizationSettings class that overrides error string translation, scans every worksheet for cells of type IsError, and writes a CSV report containing workbook name, locale, worksheet, cell address, original error text and its localized version. Processing errors are also captured in the report.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the folder containing workbooks.
            // If a command‑line argument is supplied, use it; otherwise use a default folder.
            string workbooksFolder = args.Length > 0 ? args[0] : "Workbooks";

            if (!Directory.Exists(workbooksFolder))
            {
                Console.WriteLine($"Folder \"{workbooksFolder}\" does not exist.");
                return;
            }

            // Prepare the report file.
            string reportPath = Path.Combine(workbooksFolder, "LocalizationReport.csv");
            using (var reportWriter = new StreamWriter(reportPath, false))
            {
                // Write CSV header.
                reportWriter.WriteLine("Workbook,Locale,Worksheet,CellAddress,OriginalError,LocalizedError");

                // Process each .xlsx file in the folder.
                string[] workbookFiles = Directory.GetFiles(workbooksFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
                foreach (string workbookFile in workbookFiles)
                {
                    string workbookName = Path.GetFileName(workbookFile);
                    Console.WriteLine($"Processing \"{workbookName}\"...");

                    try
                    {
                        // Ensure the file exists before loading.
                        if (!File.Exists(workbookFile))
                            throw new FileNotFoundException("Workbook file not found.", workbookFile);

                        // Load the workbook.
                        Workbook wb = new Workbook(workbookFile);

                        // Determine a locale for this workbook (demo logic based on file name).
                        string locale = DetermineLocaleFromFileName(workbookName);

                        // Create and configure custom globalization settings.
                        SettableGlobalizationSettings gSettings = CreateCustomGlobalizationSettings(locale);
                        wb.Settings.GlobalizationSettings = gSettings;

                        // Scan all worksheets for error cells.
                        for (int wsIdx = 0; wsIdx < wb.Worksheets.Count; wsIdx++)
                        {
                            Worksheet ws = wb.Worksheets[wsIdx];
                            Cells cells = ws.Cells;

                            // Use the used range (Range) for performance.
                            Aspose.Cells.Range usedRange = cells.MaxDisplayRange;
                            int startRow = usedRange.FirstRow;
                            int endRow = usedRange.FirstRow + usedRange.RowCount - 1;
                            int startCol = usedRange.FirstColumn;
                            int endCol = usedRange.FirstColumn + usedRange.ColumnCount - 1;

                            for (int row = startRow; row <= endRow; row++)
                            {
                                for (int col = startCol; col <= endCol; col++)
                                {
                                    Cell cell = cells[row, col];
                                    if (cell.Type == CellValueType.IsError)
                                    {
                                        string originalError = cell.StringValue; // e.g. "#N/A"
                                        string localizedError = gSettings.GetErrorValueString(originalError);

                                        string cellAddress = cell.Name; // e.g. "B2"
                                        // Write a line to the CSV report.
                                        reportWriter.WriteLine($"{EscapeCsv(workbookName)},{EscapeCsv(locale)},{EscapeCsv(ws.Name)},{EscapeCsv(cellAddress)},{EscapeCsv(originalError)},{EscapeCsv(localizedError)}");
                                    }
                                }
                            }
                        }

                        Console.WriteLine($"Finished \"{workbookName}\" (locale: {locale}).");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing \"{workbookName}\": {ex.Message}");
                        // Record the failure in the report.
                        reportWriter.WriteLine($"{EscapeCsv(workbookName)},ERROR,---,---,---,\"{EscapeCsv(ex.Message)}\"");
                    }
                }
            }

            Console.WriteLine($"Localization report generated at: {reportPath}");
        }

        private static string DetermineLocaleFromFileName(string fileName)
        {
            string lower = fileName.ToLowerInvariant();
            if (lower.Contains("ru")) return "ru-RU";      // Russian
            if (lower.Contains("fr")) return "fr-FR";      // French
            if (lower.Contains("de")) return "de-DE";      // German
            if (lower.Contains("es")) return "es-ES";      // Spanish
            // Default locale (English - United States)
            return "en-US";
        }

        private static SettableGlobalizationSettings CreateCustomGlobalizationSettings(string locale)
        {
            var settings = new CustomGlobalizationSettings(locale);

            // Example: customize boolean strings for a few locales.
            switch (locale)
            {
                case "ru-RU":
                    settings.SetBooleanValueString(true, "ИСТИНА");
                    settings.SetBooleanValueString(false, "ЛОЖЬ");
                    break;
                case "fr-FR":
                    settings.SetBooleanValueString(true, "VRAI");
                    settings.SetBooleanValueString(false, "FAUX");
                    break;
                case "de-DE":
                    settings.SetBooleanValueString(true, "WAHR");
                    settings.SetBooleanValueString(false, "FALSCH");
                    break;
                case "es-ES":
                    settings.SetBooleanValueString(true, "VERDADERO");
                    settings.SetBooleanValueString(false, "FALSO");
                    break;
                default:
                    // Keep default English strings.
                    break;
            }

            return settings;
        }

        // Custom globalization settings that overrides error string translation.
        private class CustomGlobalizationSettings : SettableGlobalizationSettings
        {
            private readonly string _locale;

            public CustomGlobalizationSettings(string locale)
            {
                _locale = locale;
            }

            public override string GetErrorValueString(string err)
            {
                var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    { "#NAME?",   _locale.StartsWith("ru") ? "#ИМЯ?" : err },
                    { "#DIV/0!",  _locale.StartsWith("ru") ? "#ДЕЛ/0!" : err },
                    { "#REF!",    _locale.StartsWith("ru") ? "#ССЫЛКА!" : err },
                    { "#VALUE!",  _locale.StartsWith("ru") ? "#ЗНАЧ!" : err },
                    { "#N/A",     _locale.StartsWith("ru") ? "#Н/Д" : err },
                    { "#NUM!",    _locale.StartsWith("ru") ? "#ЧИСЛО!" : err },
                    { "#NULL!",   _locale.StartsWith("ru") ? "#ПУСТО!" : err }
                };

                return map.TryGetValue(err, out string localized) ? localized : base.GetErrorValueString(err);
            }
        }

        private static string EscapeCsv(string field)
        {
            if (field == null) return "";
            if (field.Contains(",") || field.Contains("\"") || field.Contains("\n") || field.Contains("\r"))
            {
                return $"\"{field.Replace("\"", "\"\"")}\"";
            }
            return field;
        }
    }
}
