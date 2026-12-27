using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Attempt to select the worksheet by name
            Worksheet selectedSheet = workbook.Worksheets["Sheet2"];
            if (selectedSheet == null)
            {
                // Fallback: use the first worksheet if "Sheet2" does not exist
                if (workbook.Worksheets.Count > 0)
                {
                    selectedSheet = workbook.Worksheets[0];
                    Console.WriteLine("Sheet2 not found. Using the first worksheet.");
                }
                else
                {
                    Console.WriteLine("The workbook contains no worksheets.");
                    return;
                }
            }

            // Make the selected sheet the active one
            workbook.Worksheets.ActiveSheetIndex = selectedSheet.Index;

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}