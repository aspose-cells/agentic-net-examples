using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook(); // creates a default workbook with one worksheet
            }

            Worksheet worksheet = workbook.Worksheets[0];

            // Select the cell to format
            Cell cell = worksheet.Cells["A1"];

            // Retrieve the current style of the cell
            Style style = cell.GetStyle();

            // NOTE: Aspose.Cells does not provide a direct property for character spacing.
            // If needed, other font properties (e.g., Size, Bold) can be adjusted here.
            // Example: style.Font.Size = 12;

            // Apply the modified style back to the cell
            cell.SetStyle(style);

            // Adjust line spacing by setting the row height (points)
            worksheet.Cells.SetRowHeight(cell.Row, 20); // 20 points row height

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}