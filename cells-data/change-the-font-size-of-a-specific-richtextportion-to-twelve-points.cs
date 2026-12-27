using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The input file \"{inputPath}\" was not found.");
            return;
        }

        try
        {
            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (you can change the index as needed)
            Worksheet sheet = workbook.Worksheets[0];

            // Access the target cell (e.g., A1). Adjust the address to the cell you need.
            Cell cell = sheet.Cells["A1"];

            // Change the font size of the cell (applies to the whole cell content)
            Style style = cell.GetStyle();
            style.Font.Size = 12; // Set font size to 12 points
            cell.SetStyle(style);

            // Save the workbook with the changes.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Catch any unexpected errors to prevent the application from crashing
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}