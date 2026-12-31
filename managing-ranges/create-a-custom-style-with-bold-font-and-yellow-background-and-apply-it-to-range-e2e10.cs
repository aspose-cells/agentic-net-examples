using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Create a custom style with bold font and yellow background
            Style customStyle = workbook.CreateStyle();
            customStyle.Font.IsBold = true;
            customStyle.Pattern = BackgroundType.Solid;
            customStyle.ForegroundColor = Color.Yellow;

            // Define the range E2:E10 (use Aspose.Cells.Range to avoid ambiguity)
            Aspose.Cells.Range targetRange = worksheet.Cells.CreateRange("E2", "E10");

            // Apply the style to the entire range
            StyleFlag flag = new StyleFlag { All = true };
            targetRange.ApplyStyle(customStyle, flag);

            // Optionally put some sample values to see the style applied
            for (int row = 1; row <= 9; row++) // rows are zero‑based; row 1 = E2
            {
                worksheet.Cells[row, 4].PutValue($"Row {row + 1}");
            }

            // Save the workbook
            string outputPath = "StyledRangeOutput.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}