// Title: C# program to list all worksheets that contain cells with the Light1 (Background1) theme background using Aspose.Cells
// Common Searches: Aspose.Cells C# find worksheets with cells using Light1 theme background | list Excel sheets that have Background1 theme color in .NET | detect cells with Light1 (Background1) theme color using Aspose.Cells API | enumerate worksheets containing theme background color in a workbook with Aspose.Cells | C# code to identify worksheets that use Light1 theme background in an Excel file
// Tags: list worksheets with Light1 theme background Aspose.Cells | detect Background1 theme color cells C# | scan used range for theme colors Aspose.Cells | enumerate Excel sheets by theme background Aspose | worksheet filtering based on cell style theme Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ListLight1ThemeWorksheets
{
    // The example loads an Excel workbook with Aspose.Cells, iterates each worksheet's used range, checks each cell's Style.BackgroundThemeColor for Background1 (the Light1 theme), collects worksheet names that contain such cells, and outputs the list of matching worksheets.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ListLight1ThemeWorksheets <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            // Ensure the workbook file exists before attempting to load it
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // List to hold worksheet names that contain Light1 (mapped to Background1) theme background cells
                List<string> worksheetsWithLight1 = new List<string>();

                // Iterate through each worksheet
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    bool containsLight1 = false;
                    Cells cells = worksheet.Cells;

                    // Determine the used range to avoid scanning empty rows/columns
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // Scan cells within the used range
                    for (int row = 0; row <= maxRow && !containsLight1; row++)
                    {
                        for (int col = 0; col <= maxCol && !containsLight1; col++)
                        {
                            Cell cell = cells[row, col];
                            if (cell == null) continue;

                            // Retrieve the cell's style
                            Style style = cell.GetStyle();

                            // BackgroundThemeColor is null if the background is not a theme color
                            ThemeColor bgTheme = style.BackgroundThemeColor;
                            if (bgTheme != null && bgTheme.ColorType == ThemeColorType.Background1)
                            {
                                // Background1 corresponds to the Light1 theme color in Excel
                                containsLight1 = true;
                            }
                        }
                    }

                    if (containsLight1)
                    {
                        worksheetsWithLight1.Add(worksheet.Name);
                    }
                }

                // Output results
                Console.WriteLine("Worksheets containing cells with Light1 (Background1) theme background:");
                if (worksheetsWithLight1.Count == 0)
                {
                    Console.WriteLine("  (none)");
                }
                else
                {
                    foreach (string name in worksheetsWithLight1)
                    {
                        Console.WriteLine($"  - {name}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}
