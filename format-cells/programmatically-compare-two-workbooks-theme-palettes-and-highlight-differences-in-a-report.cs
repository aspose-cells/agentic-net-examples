// Title: Generate a highlighted theme palette comparison report for two Excel workbooks using Aspose.Cells for .NET
// Common Searches: how to compare Excel workbook theme colors with Aspose.Cells in C# | generate a report of differing theme palette colors between two .xlsx files using Aspose.Cells | C# code sample for retrieving ThemeColorType values and marking mismatches in a comparison sheet | Aspose.Cells GetThemeColor example for comparing two workbooks | create a theme palette difference Excel file using Aspose.Cells .NET
// Tags: Aspose.Cells theme palette analysis | C# generate theme color difference report | highlight mismatched theme colors in Excel | retrieve ThemeColorType values Aspose.Cells | create theme comparison workbook .NET

using System;
using System.Drawing;
using System.Collections.Generic;
using Aspose.Cells;

namespace ThemePaletteComparer
{
    // The example loads two Excel workbooks, iterates through all ThemeColorType values using GetThemeColor, writes each color's name and hex code to a new report workbook, flags rows where the colors differ with a distinct style, auto‑fits columns, and saves the comparison as ThemeComparisonReport.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Input workbook paths (provide via command line or use defaults)
            string workbookPath1 = args.Length > 0 ? args[0] : "Workbook1.xlsx";
            string workbookPath2 = args.Length > 1 ? args[1] : "Workbook2.xlsx";

            // Validate input files
            if (!System.IO.File.Exists(workbookPath1))
            {
                Console.WriteLine($"Error: File not found - {workbookPath1}");
                return;
            }
            if (!System.IO.File.Exists(workbookPath2))
            {
                Console.WriteLine($"Error: File not found - {workbookPath2}");
                return;
            }

            try
            {
                // Load the two workbooks
                Workbook wb1 = new Workbook(workbookPath1);
                Workbook wb2 = new Workbook(workbookPath2);

                // Prepare a new workbook for the comparison report
                Workbook reportWb = new Workbook();
                Worksheet reportSheet = reportWb.Worksheets[0];
                Cells cells = reportSheet.Cells;

                // Header row
                cells[0, 0].PutValue("Theme Color Type");
                cells[0, 1].PutValue($"{System.IO.Path.GetFileName(workbookPath1)} Color");
                cells[0, 2].PutValue($"{System.IO.Path.GetFileName(workbookPath2)} Color");
                cells[0, 3].PutValue("Same?");

                // Style for header
                Style headerStyle = reportWb.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.Pattern = BackgroundType.Solid;
                headerStyle.ForegroundColor = Color.LightGray;
                StyleFlag headerFlag = new StyleFlag { All = true };
                cells[0, 0].SetStyle(headerStyle, headerFlag);
                cells[0, 1].SetStyle(headerStyle, headerFlag);
                cells[0, 2].SetStyle(headerStyle, headerFlag);
                cells[0, 3].SetStyle(headerStyle, headerFlag);

                // Style for differing rows
                Style diffStyle = reportWb.CreateStyle();
                diffStyle.Pattern = BackgroundType.Solid;
                diffStyle.ForegroundColor = Color.LightSalmon;
                StyleFlag diffFlag = new StyleFlag { All = true };

                // Get all ThemeColorType values
                ThemeColorType[] themeTypes = (ThemeColorType[])Enum.GetValues(typeof(ThemeColorType));

                int rowIndex = 1;
                foreach (ThemeColorType type in themeTypes)
                {
                    // Retrieve theme colors from both workbooks
                    Color color1 = wb1.GetThemeColor(type);
                    Color color2 = wb2.GetThemeColor(type);

                    // Populate cells
                    cells[rowIndex, 0].PutValue(type.ToString());
                    cells[rowIndex, 1].PutValue(ColorToHex(color1));
                    cells[rowIndex, 2].PutValue(ColorToHex(color2));
                    bool same = color1.ToArgb() == color2.ToArgb();
                    cells[rowIndex, 3].PutValue(same ? "Yes" : "No");

                    // Highlight differences
                    if (!same)
                    {
                        for (int col = 0; col <= 3; col++)
                        {
                            cells[rowIndex, col].SetStyle(diffStyle, diffFlag);
                        }
                    }

                    rowIndex++;
                }

                // Auto-fit columns for better readability
                reportSheet.AutoFitColumns();

                // Save the report
                string reportPath = "ThemeComparisonReport.xlsx";
                reportWb.Save(reportPath);
                Console.WriteLine($"Theme comparison report generated: {reportPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }

        private static string ColorToHex(Color color)
        {
            // If the color is empty (e.g., not defined), return a placeholder
            if (color.IsEmpty)
                return "N/A";

            return $"#{color.R:X2}{color.G:X2}{color.B:X2}";
        }
    }
}
