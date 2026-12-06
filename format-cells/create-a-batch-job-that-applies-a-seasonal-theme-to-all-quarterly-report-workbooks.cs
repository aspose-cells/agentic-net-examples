// Title: Apply a seasonal theme to multiple quarterly report workbooks using Aspose.Cells for .NET (C#)
// Common Searches: C# code to copy an Excel theme from a template workbook to every file in a directory with Aspose.Cells | How to batch apply a custom theme to .xls and .xlsx reports using Aspose.Cells | Apply a bold dark‑green header style to the first row of all worksheets while copying a theme in Aspose.Cells C# | Save processed workbooks in their original format after applying a theme with Aspose.Cells | Create an output folder automatically when running a batch Excel theme job in Aspose.Cells
// Tags: apply seasonal theme across workbooks Aspose.Cells | batch processing Excel files Aspose.Cells C# | apply header row style across worksheets Aspose.Cells | preserve original Excel format on save Aspose.Cells | auto-create output folder Aspose.Cells batch job

using System;
using System.IO;
using Aspose.Cells;

namespace SeasonalThemeBatchJob
{
    // The C# console application validates input paths, loads a seasonal theme workbook once, enumerates all .xls and .xlsx files in a specified reports folder, copies the theme to each workbook, optionally styles the first‑row header with a bold dark‑green format, and saves the result either to a given output directory or overwrites the original files while preserving each workbook’s original file format.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the folder containing quarterly report workbooks.
        /// args[1] - Path to the seasonal theme workbook (template that holds the desired theme).
        /// args[2] (optional) - Path to the output folder. If omitted, original files are overwritten.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: SeasonalThemeBatchJob <ReportsFolder> <ThemeWorkbook> [OutputFolder]");
                    return;
                }

                string reportsFolder = args[0];
                string themeWorkbookPath = args[1];
                string? outputFolder = args.Length >= 3 ? args[2] : null; // nullable to allow null assignment

                if (!Directory.Exists(reportsFolder))
                {
                    Console.WriteLine($"Error: Reports folder does not exist: {reportsFolder}");
                    return;
                }

                if (!File.Exists(themeWorkbookPath))
                {
                    Console.WriteLine($"Error: Theme workbook not found: {themeWorkbookPath}");
                    return;
                }

                if (outputFolder != null && !Directory.Exists(outputFolder))
                {
                    Console.WriteLine($"Output folder does not exist. Creating: {outputFolder}");
                    Directory.CreateDirectory(outputFolder);
                }

                // Load the theme workbook once – it will be used as the source for CopyTheme
                using (Workbook themeWorkbook = new Workbook(themeWorkbookPath))
                {
                    // Get all Excel files in the reports folder (including .xls and .xlsx)
                    string[] reportFiles = Directory.GetFiles(reportsFolder, "*.*", SearchOption.TopDirectoryOnly);
                    int processedCount = 0;

                    foreach (string reportPath in reportFiles)
                    {
                        string extension = Path.GetExtension(reportPath).ToLowerInvariant();
                        if (extension != ".xlsx" && extension != ".xls")
                        {
                            // Skip non‑Excel files
                            continue;
                        }

                        // Skip the theme workbook itself if it resides in the same folder
                        if (Path.GetFullPath(reportPath).Equals(Path.GetFullPath(themeWorkbookPath), StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        // Ensure the report file exists before attempting to load
                        if (!File.Exists(reportPath))
                        {
                            Console.WriteLine($"Warning: Report file not found (skipped): {reportPath}");
                            continue;
                        }

                        try
                        {
                            using (Workbook reportWorkbook = new Workbook(reportPath))
                            {
                                // Apply the seasonal theme from the template workbook
                                reportWorkbook.CopyTheme(themeWorkbook);

                                // OPTIONAL: Apply a simple header style to the first row of each worksheet
                                ApplyHeaderStyle(reportWorkbook);

                                // Determine where to save the modified workbook
                                string savePath;
                                if (outputFolder != null)
                                {
                                    string fileName = Path.GetFileName(reportPath);
                                    savePath = Path.Combine(outputFolder, fileName);
                                }
                                else
                                {
                                    // Overwrite the original file
                                    savePath = reportPath;
                                }

                                // Save the workbook using the same format it was loaded with
                                SaveFormat format = extension == ".xls" ? SaveFormat.Excel97To2003 : SaveFormat.Xlsx;
                                reportWorkbook.Save(savePath, format);
                                Console.WriteLine($"Processed: {Path.GetFileName(reportPath)}");
                                processedCount++;
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to process '{reportPath}': {ex.Message}");
                        }
                    }

                    Console.WriteLine($"Batch job completed. Total workbooks processed: {processedCount}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        /// <param name="workbook">The workbook to modify.</param>
        private static void ApplyHeaderStyle(Workbook workbook)
        {
            // Create a style once and reuse it
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.Font.Color = System.Drawing.Color.White;
            headerStyle.ForegroundColor = System.Drawing.Color.DarkGreen;
            headerStyle.Pattern = BackgroundType.Solid;

            StyleFlag styleFlag = new StyleFlag
            {
                FontBold = true,
                FontColor = true,
                CellShading = true
            };

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Assume the first row (row 0) contains headers
                Cells cells = sheet.Cells;
                int lastColumn = cells.MaxColumn + 1; // MaxColumn is zero‑based
                if (lastColumn == 0) continue; // Empty sheet

                // Create a range that covers the header row
                Aspose.Cells.Range headerRange = cells.CreateRange(0, 0, 1, lastColumn);
                headerRange.ApplyStyle(headerStyle, styleFlag);
            }
        }
    }
}
