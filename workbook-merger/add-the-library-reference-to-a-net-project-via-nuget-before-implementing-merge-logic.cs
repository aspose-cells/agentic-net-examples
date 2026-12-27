using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // ------------------------------------------------------------
        // Prerequisite: Add Aspose.Cells to the project via NuGet:
        //   dotnet add package Aspose.Cells
        // ------------------------------------------------------------

        // Expected command line:
        //   MergeExcel.exe <output.xlsx> <input1.xlsx> <input2.xlsx> [<input3.xlsx> ...]
        if (args.Length < 3)
        {
            Console.WriteLine("Usage: MergeExcel.exe <output.xlsx> <input1.xlsx> <input2.xlsx> [<input3.xlsx> ...]");
            return;
        }

        string outputPath = args[0];
        string[] inputPaths = new string[args.Length - 1];
        Array.Copy(args, 1, inputPaths, 0, inputPaths.Length);

        // Verify that each input file exists before proceeding.
        foreach (var path in inputPaths)
        {
            if (!File.Exists(path))
            {
                Console.WriteLine($"Error: Input file not found: {path}");
                return;
            }
        }

        // Ensure the output directory exists.
        try
        {
            string outDir = Path.GetDirectoryName(outputPath) ?? string.Empty;
            if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
            {
                Directory.CreateDirectory(outDir);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error creating output directory: {ex.Message}");
            return;
        }

        try
        {
            // Create an empty workbook that will hold the merged result.
            Workbook mergedWorkbook = new Workbook();
            // Remove the default empty worksheet that Aspose.Cells creates.
            mergedWorkbook.Worksheets.Clear();

            int uniqueCounter = 0;

            foreach (var inputPath in inputPaths)
            {
                Workbook srcWorkbook;
                try
                {
                    srcWorkbook = new Workbook(inputPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook '{inputPath}': {ex.Message}");
                    return;
                }

                // Iterate over each worksheet in the source workbook.
                foreach (Worksheet srcSheet in srcWorkbook.Worksheets)
                {
                    // Copy the worksheet into the merged workbook.
                    int newSheetIndex = mergedWorkbook.Worksheets.AddCopy(srcSheet.Name);
                    Worksheet newSheet = mergedWorkbook.Worksheets[newSheetIndex];

                    // Ensure the sheet name is unique within the merged workbook.
                    string desiredName = srcSheet.Name;
                    while (mergedWorkbook.Worksheets.Any(ws => ws.Name.Equals(desiredName, StringComparison.OrdinalIgnoreCase)))
                    {
                        desiredName = $"{srcSheet.Name}_{uniqueCounter}";
                        uniqueCounter++;
                    }
                    newSheet.Name = desiredName;
                }
            }

            // Save the merged workbook to the specified output path.
            mergedWorkbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Successfully merged {inputPaths.Length} workbook(s) into '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during the merge operation:");
            Console.WriteLine(ex.Message);
        }
    }
}