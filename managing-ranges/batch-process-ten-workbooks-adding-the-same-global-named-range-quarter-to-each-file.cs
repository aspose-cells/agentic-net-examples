using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Folder paths – adjust as needed
        string inputFolder = Path.Combine(Directory.GetCurrentDirectory(), "Input");
        string outputFolder = Path.Combine(Directory.GetCurrentDirectory(), "Output");

        // Ensure the output directory exists
        if (!Directory.Exists(outputFolder))
        {
            Directory.CreateDirectory(outputFolder);
        }

        // Process ten workbooks named Workbook1.xlsx … Workbook10.xlsx
        for (int i = 1; i <= 10; i++)
        {
            string inputFile = Path.Combine(inputFolder, $"Workbook{i}.xlsx");
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"[Warning] Input file not found: {inputFile}");
                continue;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Use the first worksheet's name for the range reference
                string firstSheetName = workbook.Worksheets[0].Name;

                // Define the global named range "Quarter"
                // Example range: A1:B4 on the first worksheet
                int nameIndex = workbook.Worksheets.Names.Add("Quarter");
                Name quarterName = workbook.Worksheets.Names[nameIndex];
                quarterName.RefersTo = $"={firstSheetName}!$A$1:$B$4";

                // Save the modified workbook
                string outputFile = Path.Combine(outputFolder, $"Workbook{i}_Quarter.xlsx");
                workbook.Save(outputFile, SaveFormat.Xlsx);

                Console.WriteLine($"[Info] Processed '{inputFile}' and saved as '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Error] Failed to process '{inputFile}': {ex.Message}");
            }
        }

        Console.WriteLine("Batch processing completed.");
    }
}