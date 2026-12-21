using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class CircularReferenceVisualizer
{
    static void Main()
    {
        const string inputPath = "InputWorkbook.xlsx";
        const string outputPath = "CircularReferenceVisualization.xlsx";

        // Verify that the input workbook exists before attempting to load it
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
            return;
        }

        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        try
        {
            // Force full calculation; any circular references will be marked in cells
            workbook.CalculateFormula();
        }
        catch (Exception ex)
        {
            // Calculation may throw, but we continue to inspect cells for circular errors
            Console.WriteLine($"Calculation warning: {ex.Message}");
        }

        bool circularFound = false;

        // Scan all worksheets and cells for circular reference errors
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

                    // Identify cells that contain a circular reference error
                    if (cell.IsFormula && cell.Type == CellValueType.IsError &&
                        cell.StringValue.IndexOf("CIRCULAR", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        circularFound = true;

                        // Highlight the cell with a bright background color
                        Style style = cell.GetStyle();
                        style.ForegroundColor = Color.Yellow;
                        style.Pattern = BackgroundType.Solid;
                        cell.SetStyle(style);

                        // Add a comment indicating the circular reference
                        try
                        {
                            Comment comment = sheet.Comments[row, col];
                            if (comment == null)
                            {
                                int commentIndex = sheet.Comments.Add(row, col);
                                comment = sheet.Comments[commentIndex];
                            }
                            comment.Note = $"Circular reference detected at {sheet.Name}!{cell.Name}";
                            comment.Width = 200;
                            comment.Height = 50;
                            comment.IsVisible = true;
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to add comment to cell {cell.Name}: {ex.Message}");
                        }
                    }
                }
            }
        }

        if (circularFound)
        {
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Visualization saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
        else
        {
            Console.WriteLine("No circular references detected.");
        }
    }
}