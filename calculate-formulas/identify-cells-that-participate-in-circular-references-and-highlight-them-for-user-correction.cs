using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

class CircularReferenceHighlighter
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists before attempting to load it
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: {inputPath}");
            return;
        }

        Workbook workbook;
        try
        {
            // Load the workbook
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // Define a highlight style (yellow background)
        Style highlightStyle = workbook.CreateStyle();
        highlightStyle.ForegroundColor = Color.Yellow;
        highlightStyle.Pattern = BackgroundType.Solid;

        // Prepare calculation options (default)
        CalculationOptions calcOptions = new CalculationOptions();

        // Iterate through all worksheets
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            Cells cells = sheet.Cells;

            // Iterate through all cells that contain formulas
            foreach (Cell cell in cells)
            {
                if (cell.IsFormula)
                {
                    try
                    {
                        // Attempt to calculate the cell value using default options
                        cell.Calculate(calcOptions);
                    }
                    catch (Exception ex)
                    {
                        // Detect circular reference via exception message
                        if (ex.Message != null && ex.Message.IndexOf("circular reference", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            // The cell participates in a circular reference – apply highlight
                            cell.SetStyle(highlightStyle);
                        }
                        // Other exceptions are ignored; they may indicate different errors
                    }
                }
            }
        }

        try
        {
            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}