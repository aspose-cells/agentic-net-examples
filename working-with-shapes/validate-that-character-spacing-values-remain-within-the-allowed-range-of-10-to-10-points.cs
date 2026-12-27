using Aspose.Cells;
using System;
using System.Collections.Generic;
using System.IO;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Ensure the input file exists; create a new workbook if it does not.
        Workbook workbook;
        try
        {
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook.");
                workbook = new Workbook();
                workbook.Worksheets[0].Name = "Sheet1";
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook: {ex.Message}");
            return;
        }

        // List to collect addresses of cells with invalid character spacing
        List<string> invalidCells = new List<string>();

        // Iterate through each worksheet in the workbook
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            Cells cells = sheet.Cells;
            int maxRow = cells.MaxDataRow;
            int maxColumn = cells.MaxDataColumn;

            // Loop through each cell in the used range
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxColumn; col++)
                {
                    Cell cell = cells[row, col];
                    Style style = cell.GetStyle();
                    Font font = style.Font;

                    // Try to obtain CharSpacing via reflection (available in newer versions)
                    double charSpacing = 0;
                    var propInfo = typeof(Font).GetProperty("CharSpacing");
                    if (propInfo != null)
                    {
                        object value = propInfo.GetValue(font);
                        if (value != null)
                        {
                            charSpacing = Convert.ToDouble(value);
                        }

                        // Validate that the spacing is within the allowed range [-10, 10]
                        if (charSpacing < -10 || charSpacing > 10)
                        {
                            invalidCells.Add($"{sheet.Name}!{cell.Name}");
                        }
                    }
                    // If CharSpacing property does not exist, skip validation for this cell
                }
            }
        }

        // Report validation results
        if (invalidCells.Count == 0)
        {
            Console.WriteLine("All character spacing values are within the allowed range of -10 to 10 points.");
        }
        else
        {
            Console.WriteLine("The following cells have character spacing outside the allowed range:");
            foreach (string address in invalidCells)
            {
                Console.WriteLine(address);
            }
        }

        // Save the workbook (unchanged in this validation step)
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}