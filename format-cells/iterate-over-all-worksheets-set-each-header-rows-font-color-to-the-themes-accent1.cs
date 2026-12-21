// Title: Set header row font color to the workbook’s Theme Accent1 across all worksheets using Aspose.Cells for .NET
// Common Searches: how to change the first row font color to the workbook theme Accent1 in C# with Aspose.Cells | apply theme accent color to header rows of every sheet in an Excel file using Aspose.Cells | C# retrieve workbook theme Accent1 color and set it for header cells in all worksheets
// Tags: GetThemeColor font styling Aspose.Cells | header row color theme Accent1 C# | loop through worksheets set first row style Aspose.Cells | Excel workbook theme color extraction .NET | bulk header formatting across sheets Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

// The code loads an XLSX workbook, obtains the Theme Accent1 color via GetThemeColor, iterates each worksheet, determines the used column range, and sets the font color of every cell in the first row to that theme color before saving the updated workbook.
class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        // Load the workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error loading workbook: {ex.Message}");
            return;
        }

        // Retrieve the theme's Accent1 color (fallback to Black if unavailable)
        Color accent1 = Color.Black;
        try
        {
            // GetThemeColor returns the color for a specified theme element
            accent1 = workbook.GetThemeColor(ThemeColorType.Accent1);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error obtaining theme accent color: {ex.Message}");
        }

        // Iterate through every worksheet
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            // Determine the last used column in the sheet
            int lastUsedColumn = sheet.Cells.MaxDataColumn;

            // If the sheet is empty, use a default column count (e.g., 10)
            if (lastUsedColumn < 0)
                lastUsedColumn = 9; // columns 0‑9

            // Apply the Accent1 font color to each cell in the first row (header row)
            for (int col = 0; col <= lastUsedColumn; col++)
            {
                Cell headerCell = sheet.Cells[0, col];
                Style style = headerCell.GetStyle();
                style.Font.Color = accent1;
                headerCell.SetStyle(style);
            }
        }

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}
