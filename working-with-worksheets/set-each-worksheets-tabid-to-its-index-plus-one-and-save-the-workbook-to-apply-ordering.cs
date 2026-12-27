using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths.
        // If not supplied, use default names in the current directory.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

        // If the input file does not exist, create a sample workbook.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file '{inputPath}' not found. Creating a sample workbook.");

            Workbook sampleWorkbook = new Workbook();

            // Ensure there are at least three worksheets for demonstration.
            sampleWorkbook.Worksheets[0].Name = "Sheet1";
            sampleWorkbook.Worksheets.Add("Sheet2");
            sampleWorkbook.Worksheets.Add("Sheet3");

            SetTabIds(sampleWorkbook);

            try
            {
                sampleWorkbook.Save(outputPath);
                Console.WriteLine($"Sample workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
            }

            return;
        }

        // Load the existing workbook and apply TabId changes.
        try
        {
            Workbook workbook = new Workbook(inputPath);
            SetTabIds(workbook);
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook '{inputPath}' processed successfully. Saved as '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error processing workbook '{inputPath}': {ex.Message}");
        }
    }

    /// <summary>
    /// Sets each worksheet's TabId to its zero‑based index plus one.
    /// </summary>
    /// <param name="workbook">The workbook whose worksheets will be updated.</param>
    static void SetTabIds(Workbook workbook)
    {
        // Iterate through all worksheets in the workbook.
        for (int i = 0; i < workbook.Worksheets.Count; i++)
        {
            Worksheet sheet = workbook.Worksheets[i];

            // TabId is a 1‑based internal identifier.
            sheet.TabId = i + 1;

            Console.WriteLine($"Worksheet '{sheet.Name}' (Index {sheet.Index}) TabId set to {sheet.TabId}");
        }
    }
}