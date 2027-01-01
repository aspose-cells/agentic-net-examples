using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: input file path and output file path
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputFilePath> <outputFilePath>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file does not exist: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Remove printer‑related settings from every worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                PageSetup ps = sheet.PageSetup;

                // Clear print area and titles
                ps.PrintArea = string.Empty;
                ps.PrintTitleRows = string.Empty;
                ps.PrintTitleColumns = string.Empty;

                // Optionally reset other page‑setup properties to defaults
                ps.Orientation = PageOrientationType.Portrait;
                ps.PaperSize = PaperSizeType.PaperA4;
                ps.Zoom = 100;
            }

            // Save the cleaned workbook as XLSX
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Clean workbook saved successfully to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}