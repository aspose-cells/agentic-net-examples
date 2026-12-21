// Title: Apply a holiday theme to calendar worksheets in multiple Excel workbooks using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells batch update workbook theme colors for holiday season | How to add festive comments to date cells in all worksheets with Aspose.Cells | Programmatically set red green gold accent colors in multiple .xlsx files using Aspose.Cells | Apply holiday styling to calendar sheets across a folder of Excel workbooks in .NET | Bulk process Excel workbooks to change theme and style date cells with Aspose.Cells
// Tags: batch theme color update Aspose.Cells | set workbook theme colors .NET | apply holiday styling to calendar worksheets | add comments to date cells Aspose.Cells | process multiple .xlsx files programmatically

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace HolidayThemeBatchProcessor
{
    // The utility scans a folder for .xlsx files, loads each workbook with Aspose.Cells, changes the theme accents to red, green, and gold, styles short‑date cells with a festive green background and bold text, inserts a holiday comment on those cells, and saves the modified workbooks to a specified output directory.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: HolidayThemeBatchProcessor.exe <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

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

            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (workbookFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in {inputFolder}");
                return;
            }

            Console.WriteLine($"Processing {workbookFiles.Length} workbook(s)...");

            foreach (string filePath in workbookFiles)
            {
                try
                {
                    ProcessWorkbook(filePath, outputFolder);
                    Console.WriteLine($"Successfully processed: {Path.GetFileName(filePath)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing {Path.GetFileName(filePath)}: {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }

        private static void ProcessWorkbook(string sourcePath, string outputFolder)
        {
            if (!File.Exists(sourcePath))
                throw new FileNotFoundException($"Source workbook not found: {sourcePath}");

            Workbook workbook;
            try
            {
                workbook = new Workbook(sourcePath);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Failed to load workbook '{sourcePath}'.", ex);
            }

            // Apply holiday theme colors (red, green, gold accents)
            ApplyHolidayThemeColors(workbook);

            // Apply calendar‑specific styling
            ApplyCalendarStyling(workbook);

            // Save the modified workbook
            string destPath = Path.Combine(outputFolder, Path.GetFileName(sourcePath));
            try
            {
                workbook.Save(destPath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook to '{destPath}': {ex.Message}");
                throw;
            }
        }

        private static void ApplyHolidayThemeColors(Workbook workbook)
        {
            // Accent1 – Red
            workbook.SetThemeColor(ThemeColorType.Accent1, Color.FromArgb(0xD9, 0x1E, 0x1E));
            // Accent2 – Green
            workbook.SetThemeColor(ThemeColorType.Accent2, Color.FromArgb(0x2E, 0x7D, 0x32));
            // Accent3 – Gold
            workbook.SetThemeColor(ThemeColorType.Accent3, Color.FromArgb(0xD4, 0xAF, 0x37));
            // Text1 – Dark (for readability)
            workbook.SetThemeColor(ThemeColorType.Text1, Color.Black);
            // Background1 – Light (for cell background)
            workbook.SetThemeColor(ThemeColorType.Background1, Color.FromArgb(0xFF, 0xFA, 0xF0));
        }

        private static void ApplyCalendarStyling(Workbook workbook)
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
                        if (cell == null) continue;

                        // Check for short date format (Number format ID 14)
                        Style style = cell.GetStyle();
                        if (style.Number == 14)
                        {
                            // Create a festive style for holiday dates
                            Style holidayStyle = workbook.CreateStyle();
                            holidayStyle.Number = 14; // short date
                            holidayStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent2, 0); // green background
                            holidayStyle.Pattern = BackgroundType.Solid;
                            holidayStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Text1, 0);
                            holidayStyle.Font.Size = 11;
                            holidayStyle.Font.IsBold = true;

                            cell.SetStyle(holidayStyle);

                            // Add a holiday comment (ignore duplicates)
                            string cellName = cell.Name; // e.g., "A1"
                            try
                            {
                                int commentIndex = sheet.Comments.Add(cellName);
                                Comment comment = sheet.Comments[commentIndex];
                                comment.Author = "Aspose";
                                comment.Note = "❄ Holiday Calendar ❄";
                            }
                            catch (Exception ex)
                            {
                                // Log but continue processing other cells
                                Console.WriteLine($"Failed to add comment to {cellName}: {ex.Message}");
                            }
                        }
                    }
                }
            }
        }
    }
}
