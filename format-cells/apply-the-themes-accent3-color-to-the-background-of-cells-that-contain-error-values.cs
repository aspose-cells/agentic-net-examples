// Title: How to color cells with error values using the Accent3 theme background in Aspose.Cells for C#
// Common Searches: Aspose.Cells C# set background color for cells that contain #N/A errors | apply theme accent color to error cells in an Excel workbook using Aspose.Cells | highlight Excel error values with Accent3 background using Aspose.Cells .NET | C# code to style cells with CellValueType.IsError in Aspose.Cells | change background of error cells to theme accent in Aspose.Cells for .NET
// Tags: theme accent background styling with Aspose.Cells | error cell highlighting using CellValueType.IsError | C# apply Accent3 color to Excel cells | solid background theme color for error values Aspose.Cells | reuse style for error cells in Aspose.Cells workbook

using System;
using System.IO;
using Aspose.Cells;

// The example loads a workbook, creates a reusable style with a solid Accent3 theme background, scans each worksheet for cells whose type is an error, applies the style to those cells, and saves the updated file.
class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
                return;
            }

            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // Create a reusable style for error cells.
            Style errorStyle = workbook.CreateStyle();
            errorStyle.Pattern = BackgroundType.Solid;
            errorStyle.BackgroundThemeColor = new ThemeColor(ThemeColorType.Accent3, 0);

            // Iterate through all worksheets.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                int maxRow = cells.MaxDataRow;
                int maxColumn = cells.MaxDataColumn;

                // Scan each cell in the used range.
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxColumn; col++)
                    {
                        Cell cell = cells[row, col];

                        // Check if the cell contains an error value.
                        if (cell.Type == CellValueType.IsError)
                        {
                            cell.SetStyle(errorStyle);
                        }
                    }
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Processing complete. Modified file saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
