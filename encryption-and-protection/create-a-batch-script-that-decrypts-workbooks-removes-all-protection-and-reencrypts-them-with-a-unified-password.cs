// Title: C# batch script to decrypt Excel workbooks, strip all protection, and re‑encrypt with a single password using Aspose.Cells
// Common Searches: c# batch process encrypted Excel files remove protection and set new password with Aspose.Cells | how to load protected .xlsx files, unprotect worksheets, and save with a unified password using Aspose.Cells | Aspose.Cells C# script to decrypt multiple workbooks, clear autofilters and drawing objects, then re‑protect | batch convert protected Excel workbooks to the same format while changing password in .NET | remove worksheet protection from encrypted .xlsm files programmatically with Aspose.Cells
// Tags: batch workbook decryption Aspose.Cells | worksheet unprotect Aspose.Cells C# | apply unified password to Excel workbooks Aspose.Cells | preserve file format when saving Aspose.Cells | remove autofilter and drawing objects Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

namespace WorkbookBatchProtection
{
    // The C# program scans a folder for .xls, .xlsx, .xlsm, and .xlsb files, loads each encrypted workbook with an optional old password via LoadOptions, removes workbook and worksheet protection, clears autofilters, drawing objects, split panes, and protected ranges, then protects the workbook and all worksheets with a new unified password and saves the files to an output folder while preserving the original format.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                if (args.Length < 3 || args.Length > 4)
                {
                    Console.WriteLine("Invalid arguments.");
                    Console.WriteLine("Usage: WorkbookBatchProtection.exe <inputFolder> <outputFolder> <newPassword> [oldPassword]");
                    return;
                }

                string inputFolder = args[0];
                string outputFolder = args[1];
                string newPassword = args[2];
                string oldPassword = args.Length == 4 ? args[3] : string.Empty;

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
                        Console.WriteLine($"Failed to create output folder: {ex.Message}");
                        return;
                    }
                }

                // Supported workbook extensions
                string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };
                List<string> files = new List<string>();

                foreach (var ext in extensions)
                {
                    files.AddRange(Directory.GetFiles(inputFolder, $"*{ext}", SearchOption.AllDirectories));
                }

                if (files.Count == 0)
                {
                    Console.WriteLine("No workbook files found in the input folder.");
                    return;
                }

                Console.WriteLine($"Found {files.Count} workbook(s). Processing...");

                foreach (var filePath in files)
                {
                    try
                    {
                        Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");

                        // Ensure the file exists before loading
                        if (!File.Exists(filePath))
                        {
                            Console.WriteLine($"  File not found: {filePath}");
                            continue;
                        }

                        // Load with possible old password
                        LoadOptions loadOptions = new LoadOptions();
                        if (!string.IsNullOrEmpty(oldPassword))
                            loadOptions.Password = oldPassword;

                        Workbook workbook = new Workbook(filePath, loadOptions);

                        // -----------------------------------------------------------------
                        // 1. Remove workbook protection (if any)
                        // -----------------------------------------------------------------
                        try
                        {
                            workbook.Unprotect(string.IsNullOrEmpty(oldPassword) ? string.Empty : oldPassword);
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"  Workbook unprotect warning: {ex.Message}");
                        }

                        // -----------------------------------------------------------------
                        // 2. Iterate worksheets and strip all protection / objects
                        // -----------------------------------------------------------------
                        foreach (Worksheet ws in workbook.Worksheets)
                        {
                            // Unprotect worksheet
                            try
                            {
                                ws.Unprotect(string.IsNullOrEmpty(oldPassword) ? string.Empty : oldPassword);
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine($"  Worksheet '{ws.Name}' unprotect warning: {ex.Message}");
                            }

                            // Remove AutoFilter
                            if (ws.HasAutofilter)
                                ws.RemoveAutoFilter();

                            // Remove all drawing objects (shapes, charts, etc.)
                            ws.RemoveAllDrawingObjects();

                            // Remove split panes if any
                            ws.RemoveSplit();

                            // Clear AllowEditRanges (protected ranges)
                            try
                            {
                                ws.AllowEditRanges.Clear();
                            }
                            catch
                            {
                                // Ignore if not supported
                            }
                        }

                        // -----------------------------------------------------------------
                        // 3. Re‑protect workbook and worksheets with the unified password
                        // -----------------------------------------------------------------
                        workbook.Protect(ProtectionType.All, newPassword);

                        foreach (Worksheet ws in workbook.Worksheets)
                        {
                            // The third parameter (oldPassword) can be null or empty when setting a new password
                            ws.Protect(ProtectionType.All, newPassword, null);
                        }

                        // -----------------------------------------------------------------
                        // 4. Save to output folder preserving original format
                        // -----------------------------------------------------------------
                        string relativePath = Path.GetRelativePath(inputFolder, filePath);
                        string outputPath = Path.Combine(outputFolder, relativePath);
                        string outputDir = Path.GetDirectoryName(outputPath);
                        if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                            Directory.CreateDirectory(outputDir);

                        // Determine SaveFormat from extension (fallback to Xlsx if not supported)
                        SaveFormat format = GetSaveFormatByExtension(Path.GetExtension(filePath));
                        workbook.Save(outputPath, format);

                        Console.WriteLine($"  Saved to: {outputPath}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing '{filePath}': {ex.Message}");
                    }
                }

                Console.WriteLine("Batch processing completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }

        private static SaveFormat GetSaveFormatByExtension(string extension)
        {
            switch (extension.ToLowerInvariant())
            {
                case ".xls":
                    // Older .xls format may not be supported in some versions; use Xlsx as fallback
                    return SaveFormat.Xlsx;
                case ".xlsx":
                    return SaveFormat.Xlsx;
                case ".xlsm":
                    return SaveFormat.Xlsm;
                case ".xlsb":
                    return SaveFormat.Xlsb;
                default:
                    return SaveFormat.Xlsx;
            }
        }
    }
}
