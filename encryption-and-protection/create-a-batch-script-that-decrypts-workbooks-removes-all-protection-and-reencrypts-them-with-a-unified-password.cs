// Title: C# batch script to decrypt, strip protection, and re‑encrypt Excel workbooks with a single password using Aspose.Cells
// Common Searches: C# Aspose.Cells batch decrypt Excel files and set a new workbook password | How to remove worksheet protection from multiple .xlsx files and re‑protect them with one password | Script to process a folder of Excel, CSV, ODS files, unprotect and re‑encrypt using Aspose.Cells | Automate bulk workbook unprotect and protect with Aspose.Cells .NET | Command line tool for changing Excel file passwords in bulk with Aspose.Cells
// Tags: batch workbook decryption Aspose.Cells .NET | remove worksheet protection Aspose.Cells | apply unified password to Excel files | process multiple spreadsheet formats Aspose.Cells | load workbook with password Aspose.Cells | save workbook preserving original format Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookBatchProtection
{
    // The C# console application scans an input directory for supported spreadsheet files, loads each workbook with an optional existing password, attempts to unprotect the workbook and its worksheets, removes auto‑filters, split panes, and drawing objects, then protects the workbook and all worksheets with a new unified password using Aspose.Cells, and finally saves the files to a matching structure in an output folder while preserving their original formats.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 4)
            {
                Console.WriteLine("Usage: WorkbookBatchProtection <inputFolder> <outputFolder> <oldPassword> <newPassword>");
                Console.WriteLine("If a workbook is not encrypted, provide an empty string for <oldPassword>.");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];
            string oldPassword = args[2];
            string newPassword = args[3];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create output folder: {outputFolder}. Error: {ex.Message}");
                    return;
                }
            }

            string[] supportedExtensions = new[] { ".xlsx", ".xls", ".xlsb", ".xlsm", ".csv", ".ods" };
            var files = Directory.GetFiles(inputFolder, "*.*", SearchOption.AllDirectories);
            int processedCount = 0;
            int errorCount = 0;

            foreach (var filePath in files)
            {
                string ext = Path.GetExtension(filePath).ToLowerInvariant();
                if (Array.IndexOf(supportedExtensions, ext) < 0)
                    continue; // skip unsupported files

                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found (skipped): {filePath}");
                    continue;
                }

                Console.WriteLine($"Processing: {filePath}");
                try
                {
                    // Load workbook with possible password
                    LoadOptions loadOptions = new LoadOptions();
                    if (!string.IsNullOrEmpty(oldPassword))
                        loadOptions.Password = oldPassword;

                    Workbook workbook = new Workbook(filePath, loadOptions);

                    // Unprotect workbook (if it was protected)
                    try
                    {
                        if (!string.IsNullOrEmpty(oldPassword))
                            workbook.Unprotect(oldPassword);
                        else
                            workbook.Unprotect(string.Empty);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Workbook unprotect ignored: {ex.Message}");
                    }

                    // Process each worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Unprotect worksheet (if it was protected)
                        try
                        {
                            if (!string.IsNullOrEmpty(oldPassword))
                                sheet.Unprotect(oldPassword);
                            else
                                sheet.Unprotect(string.Empty);
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"  Worksheet '{sheet.Name}' unprotect ignored: {ex.Message}");
                        }

                        // Remove optional features
                        try { sheet.RemoveAutoFilter(); } catch { }
                        try { sheet.RemoveSplit(); } catch { }
                        try { sheet.RemoveAllDrawingObjects(); } catch { }
                    }

                    // Apply unified protection
                    workbook.Protect(ProtectionType.All, newPassword);
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        sheet.Protect(ProtectionType.All, newPassword, null);
                    }

                    // Determine save format
                    SaveFormat saveFormat = GetSaveFormatFromExtension(ext);
                    string relativePath = Path.GetRelativePath(inputFolder, filePath);
                    string outputPath = Path.Combine(outputFolder, relativePath);
                    string outputDir = Path.GetDirectoryName(outputPath);
                    if (!Directory.Exists(outputDir))
                        Directory.CreateDirectory(outputDir);

                    // Save workbook (password already set via Protect)
                    workbook.Save(outputPath, saveFormat);
                    Console.WriteLine($"  Saved to: {outputPath}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing file '{filePath}': {ex.Message}");
                    errorCount++;
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Processing completed. Success: {processedCount}, Errors: {errorCount}");
        }

        private static SaveFormat GetSaveFormatFromExtension(string ext)
        {
            return ext switch
            {
                ".xlsx" => SaveFormat.Xlsx,
                ".xlsm" => SaveFormat.Xlsx,
                ".xlsb" => SaveFormat.Xlsb,
                ".csv" => SaveFormat.Csv,
                ".ods" => SaveFormat.Ods,
                ".xls" => SaveFormat.Xlsx, // fallback
                _ => SaveFormat.Xlsx,
            };
        }
    }
}
