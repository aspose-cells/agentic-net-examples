using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 0 - Path to the input Excel file
        // 1 - Path to the output Excel file
        // 2 - View mode flag: "preview" for Page Break Preview, "normal" for Normal view
        if (args.Length < 3)
        {
            Console.WriteLine("Usage: Program.exe <input.xlsx> <output.xlsx> <preview|normal>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];
        string mode = args[2].Trim().ToLowerInvariant();

        bool isPreview;
        if (mode == "preview")
        {
            isPreview = true;
        }
        else if (mode == "normal")
        {
            isPreview = false;
        }
        else
        {
            Console.WriteLine("Invalid view mode. Use \"preview\" or \"normal\".");
            return;
        }

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file does not exist: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook from the specified file
            Workbook workbook = new Workbook(inputPath);

            // Iterate through all worksheets and set the view mode
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                sheet.IsPageBreakPreview = isPreview;
                Console.WriteLine($"Worksheet \"{sheet.Name}\" set to {(isPreview ? "Page Break Preview" : "Normal")} view.");
            }

            // Save the modified workbook to the output path
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}