// Title: C# batch decrypt encrypted Excel .xlsx files, redact email and SSN, and re‑encrypt with a new password using Aspose.Cells
// Common Searches: how to decrypt multiple password‑protected .xlsx files in C# with Aspose.Cells and apply a new password | C# code to redact email addresses and social security numbers in encrypted Excel workbooks using Aspose.Cells | batch processing of encrypted Excel files: load with old password, sanitize data, and save with new write‑protection password | using a JSON password map to open and re‑encrypt Excel files with Aspose.Cells .NET | automate sanitization of sensitive data in protected Excel spreadsheets with Aspose.Cells
// Tags: batch decrypt xlsx Aspose.Cells .NET | sanitize email ssn cells Aspose.Cells | re‑encrypt workbook with new password Aspose.Cells | load workbook with password map JSON | write protection password Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Text.Json;
using Aspose.Cells;

namespace BatchDecryptSanitizeEncrypt
{
    // The example reads a folder of password‑protected .xlsx files, uses a JSON file that maps each filename to its current password, loads each workbook with Aspose.Cells, redacts email addresses and SSNs via regex, applies a new write‑protection password, and saves the sanitized workbooks to a 'Processed' subdirectory.
    class Program
    {
        // Simple data sanitization rules
        private static readonly Regex EmailRegex = new Regex(@"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", RegexOptions.Compiled);
        private static readonly Regex SsnRegex = new Regex(@"\b\d{3}-\d{2}-\d{4}\b", RegexOptions.Compiled);

        static void Main(string[] args)
        {
            try
            {
                // Expect three arguments:
                // 1. Input folder containing encrypted Excel files
                // 2. Path to JSON file that maps file names to their current passwords
                // 3. New password to apply to all processed files
                if (args.Length != 3)
                {
                    Console.WriteLine("Usage: BatchDecryptSanitizeEncrypt <inputFolder> <passwordMapJson> <newPassword>");
                    return;
                }

                string inputFolder = args[0];
                string passwordMapPath = args[1];
                string newPassword = args[2];

                if (!Directory.Exists(inputFolder))
                {
                    Console.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
                    return;
                }

                if (!File.Exists(passwordMapPath))
                {
                    Console.WriteLine($"Error: Password map file \"{passwordMapPath}\" not found.");
                    return;
                }

                // Load password map (file name => old password)
                Dictionary<string, string> passwordMap;
                try
                {
                    string json = File.ReadAllText(passwordMapPath);
                    passwordMap = JsonSerializer.Deserialize<Dictionary<string, string>>(json);
                    if (passwordMap == null)
                    {
                        Console.WriteLine("Error: Password map JSON is empty or malformed.");
                        return;
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error reading password map: {ex.Message}");
                    return;
                }

                // Prepare output folder
                string outputFolder = Path.Combine(inputFolder, "Processed");
                Directory.CreateDirectory(outputFolder);

                // Process each .xlsx file in the input folder
                string[] files = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
                foreach (string filePath in files)
                {
                    string fileName = Path.GetFileName(filePath);
                    Console.WriteLine($"Processing \"{fileName}\"...");

                    if (!passwordMap.TryGetValue(fileName, out string oldPassword))
                    {
                        Console.WriteLine($"  Skipped: No password entry found for \"{fileName}\" in the map.");
                        continue;
                    }

                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"  Skipped: File \"{filePath}\" does not exist.");
                        continue;
                    }

                    try
                    {
                        // Load workbook with the old password
                        LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                        {
                            Password = oldPassword
                        };
                        Workbook workbook = new Workbook(filePath, loadOptions);

                        // Sanitize data
                        SanitizeWorkbook(workbook);

                        // Apply new password (write protection)
                        workbook.Settings.WriteProtection.Password = newPassword;

                        // Save sanitized workbook
                        string outputPath = Path.Combine(outputFolder, fileName);
                        workbook.Save(outputPath, SaveFormat.Xlsx);

                        Console.WriteLine($"  Success: Saved sanitized file to \"{outputPath}\".");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Error processing \"{fileName}\": {ex.Message}");
                    }
                }

                Console.WriteLine("Batch processing completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        /// <param name="workbook">The workbook to sanitize.</param>
        private static void SanitizeWorkbook(Workbook workbook)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell == null || cell.Type != CellValueType.IsString)
                            continue;

                        string original = cell.StringValue;
                        string sanitized = original;

                        if (EmailRegex.IsMatch(original))
                            sanitized = EmailRegex.Replace(sanitized, "[REDACTED EMAIL]");

                        if (SsnRegex.IsMatch(original))
                            sanitized = SsnRegex.Replace(sanitized, "[REDACTED SSN]");

                        if (!sanitized.Equals(original))
                            cell.PutValue(sanitized);
                    }
                }
            }
        }
    }
}
