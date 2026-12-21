// Title: Generate an Excel workbook that reports the count of each theme accent color used in every worksheet with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# count how many cells use Accent3 theme color in each worksheet | Create a theme accent color usage summary per sheet using Aspose.Cells | C# program to list Accent1‑Accent6 occurrences across all worksheets in an Excel file | How to generate a report of theme color usage with Aspose.Cells .NET | Scan Excel cells for font and fill theme colors and output counts with Aspose.Cells
// Tags: Aspose.Cells count theme accent colors per worksheet | C# build Excel report of theme color distribution | use ThemeColorType enumeration to tally accent colors | extract font and fill theme colors from cells Aspose.Cells | auto‑fit columns in generated Excel report Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ThemeAccentColorReport
{
    // The sample loads a source workbook, creates a new workbook named "Theme Accent Usage", iterates through each worksheet, scans the used cell range, checks font, foreground, and background theme colors, increments counters for Accent1‑Accent6, writes the worksheet name and counts to the report sheet, auto‑fits columns, and saves the result as ThemeAccentColorReport.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Input workbook path (first argument) or default file name
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            // Output report path
            string outputPath = "ThemeAccentColorReport.xlsx";

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(inputPath);

                // Prepare a new workbook for the report
                Workbook reportWorkbook = new Workbook();
                Worksheet reportSheet = reportWorkbook.Worksheets[0];
                reportSheet.Name = "Theme Accent Usage";

                // Write header row
                reportSheet.Cells[0, 0].PutValue("Worksheet");
                for (int i = 1; i <= 6; i++)
                {
                    reportSheet.Cells[0, i].PutValue($"Accent{i} Count");
                }

                int reportRow = 1; // start after header

                // Iterate through each worksheet in the source workbook
                foreach (Worksheet ws in sourceWorkbook.Worksheets)
                {
                    // Initialize counters for Accent1..Accent6
                    Dictionary<ThemeColorType, int> accentCounts = new Dictionary<ThemeColorType, int>();
                    for (int i = 1; i <= 6; i++)
                    {
                        ThemeColorType type = (ThemeColorType)Enum.Parse(typeof(ThemeColorType), $"Accent{i}");
                        accentCounts[type] = 0;
                    }

                    // Determine the used range to avoid scanning the entire sheet
                    int maxRow = ws.Cells.MaxDataRow;
                    int maxCol = ws.Cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = ws.Cells[row, col];
                            if (cell == null)
                                continue;

                            // Skip cells that have no value and no formula
                            if (cell.Value == null && string.IsNullOrEmpty(cell.Formula))
                                continue;

                            Style style = cell.GetStyle();

                            // Check Font theme color
                            IncrementIfAccent(style.Font.ThemeColor, accentCounts);

                            // Check Foreground theme color
                            IncrementIfAccent(style.ForegroundThemeColor, accentCounts);

                            // Check Background theme color
                            IncrementIfAccent(style.BackgroundThemeColor, accentCounts);
                        }
                    }

                    // Write results to the report sheet
                    reportSheet.Cells[reportRow, 0].PutValue(ws.Name);
                    for (int i = 1; i <= 6; i++)
                    {
                        ThemeColorType type = (ThemeColorType)Enum.Parse(typeof(ThemeColorType), $"Accent{i}");
                        reportSheet.Cells[reportRow, i].PutValue(accentCounts[type]);
                    }

                    reportRow++;
                }

                // Auto-fit columns for better readability
                reportSheet.AutoFitColumns();

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the report workbook
                reportWorkbook.Save(outputPath);
                Console.WriteLine($"Theme accent color usage report generated successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the report:");
                Console.WriteLine(ex.Message);
            }
        }

        // Increment counter if the provided ThemeColor belongs to an accent range
        private static void IncrementIfAccent(ThemeColor themeColor, Dictionary<ThemeColorType, int> counts)
        {
            if (themeColor == null)
                return;

            ThemeColorType type = themeColor.ColorType;
            if (type >= ThemeColorType.Accent1 && type <= ThemeColorType.Accent6)
            {
                if (counts.ContainsKey(type))
                    counts[type]++;
                else
                    counts[type] = 1; // safety, though dictionary is pre‑populated
            }
        }
    }
}
