using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Add sample text to cell A1
            Cell cell = sheet.Cells["A1"];
            cell.PutValue("This cell uses a custom style with vertical alignment, text wrapping, and indent.");

            // Create a custom style
            Style customStyle = workbook.CreateStyle();

            // Set vertical alignment (center)
            customStyle.VerticalAlignment = TextAlignmentType.Center;

            // Enable text wrapping
            customStyle.IsTextWrapped = true;

            // Set indent (acts like space before)
            customStyle.IndentLevel = 1; // 1 character indent

            // Apply the custom style to the cell
            cell.SetStyle(customStyle);

            // Define output file path
            string outputPath = "CustomCellStyle.xlsx";

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to: {Path.GetFullPath(outputPath)}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}