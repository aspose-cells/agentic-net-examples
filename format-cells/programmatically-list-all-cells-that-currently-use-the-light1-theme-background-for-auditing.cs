// Title: How to list all cells with the Light1 (Background1) theme background in an Excel workbook using Aspose.Cells for .NET
// Common Searches: C# code to find cells that use Light1 theme background with Aspose.Cells | Aspose.Cells enumerate cells having Background1 theme color in a workbook | audit an Excel file for cells styled with Light1 background using .NET | retrieve addresses of cells with Light1 theme background in C# Aspose.Cells example
// Tags: enumerate cells by theme background Aspose.Cells | list cells with Background1 theme color .NET | audit Excel workbook theme background C# | retrieve cell addresses using Light1 theme Aspose.Cells | scan used range for theme background cells Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace Light1ThemeAuditor
{
    // The sample loads an Excel workbook, iterates through each worksheet's used range, checks each cell's style for a BackgroundThemeColor of type Background1 (Light1), records the cell addresses in A1 notation with the sheet name, and outputs the list of matching cells together with a total count.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path
            string workbookPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                Console.WriteLine("Please provide the path to the Excel file as the first argument.");
                return;
            }

            // Verify that the file exists before attempting to load it
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found at '{workbookPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                List<string> cellsUsingLight1 = new List<string>();

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid scanning the entire sheet
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // Scan each cell within the used range
                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Skip empty cells (no value)
                            if (cell == null || cell.Type == CellValueType.IsNull)
                                continue;

                            Style style = cell.GetStyle();

                            // BackgroundThemeColor may be null if the background is not a theme color
                            ThemeColor bgThemeColor = style.BackgroundThemeColor;
                            if (bgThemeColor != null && bgThemeColor.ColorType == ThemeColorType.Background1)
                            {
                                // Record the address in A1 notation with sheet name
                                string address = $"{sheet.Name}!{cell.Name}";
                                cellsUsingLight1.Add(address);
                            }
                        }
                    }
                }

                // Output the results
                Console.WriteLine("=== Cells Using Light1 (Background1) Theme Background ===");
                if (cellsUsingLight1.Count == 0)
                {
                    Console.WriteLine("No cells with Light1 theme background were found.");
                }
                else
                {
                    foreach (string addr in cellsUsingLight1)
                    {
                        Console.WriteLine(addr);
                    }
                    Console.WriteLine($"\nTotal cells found: {cellsUsingLight1.Count}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}
