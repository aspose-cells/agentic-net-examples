// Title: Combine several Excel files into one workbook and auto‑fit columns with Aspose.Cells for .NET (C#)
// Common Searches: C# how to merge multiple .xlsx files into a single workbook using Aspose.Cells | Aspose.Cells C# auto fit column widths after copying worksheets | programmatically combine Excel workbooks and adjust column widths with Aspose.Cells | merge Excel workbooks and apply AutoFitColumns to all sheets in .NET | save merged Excel workbook as .xlsx after auto‑fitting columns with Aspose.Cells
// Tags: merge excel workbooks Aspose.Cells C# | auto fit columns Aspose.Cells | copy worksheets Aspose.Cells | save merged workbook as xlsx Aspose.Cells | remove default worksheet Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace MergeAndAutoFit
{
    // The C# utility validates input files, loads each workbook, copies all worksheets into a new workbook (removing the default sheet), applies AutoFitColumns to every worksheet, ensures the output directory exists, and saves the combined workbook as an .xlsx file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected usage:
            // MergeAndAutoFit.exe output.xlsx input1.xlsx input2.xlsx [input3.xlsx ...]
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: MergeAndAutoFit.exe <output.xlsx> <input1.xlsx> [<input2.xlsx> ...]");
                return;
            }

            string outputPath = args[0];
            string[] inputFiles = new string[args.Length - 1];
            Array.Copy(args, 1, inputFiles, 0, inputFiles.Length);

            // Validate input files
            foreach (string file in inputFiles)
            {
                if (!File.Exists(file))
                {
                    Console.WriteLine($"Error: Input file not found - {file}");
                    return;
                }
            }

            try
            {
                // Create an empty workbook that will hold the merged result
                Workbook mergedWorkbook = new Workbook();

                // Remove the default empty worksheet created by the constructor
                if (mergedWorkbook.Worksheets.Count > 0)
                {
                    mergedWorkbook.Worksheets.RemoveAt(0);
                }

                foreach (string inputFile in inputFiles)
                {
                    try
                    {
                        // Load each source workbook
                        Workbook sourceWorkbook = new Workbook(inputFile);

                        // Copy each worksheet from the source into the merged workbook
                        foreach (Worksheet sourceSheet in sourceWorkbook.Worksheets)
                        {
                            // Add a copy of the source worksheet by name
                            mergedWorkbook.Worksheets.AddCopy(sourceSheet.Name);
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to process file '{inputFile}': {ex.Message}");
                        return;
                    }
                }

                // Apply AutoFit to all columns in every worksheet of the merged workbook
                foreach (Worksheet sheet in mergedWorkbook.Worksheets)
                {
                    sheet.AutoFitColumns();
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the merged workbook
                mergedWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Merged workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
