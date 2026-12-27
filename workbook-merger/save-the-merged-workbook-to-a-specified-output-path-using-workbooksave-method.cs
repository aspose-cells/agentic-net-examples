using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace MergeWorkbooksDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   MergeWorkbooksDemo.exe <input1.xlsx> <input2.xlsx> ... <output.xlsx>
        /// The last argument is the output file path; all preceding arguments are input workbooks to merge.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args == null || args.Length < 2)
                {
                    Console.WriteLine("Usage: MergeWorkbooksDemo.exe <input1.xlsx> <input2.xlsx> ... <output.xlsx>");
                    return;
                }

                // Separate input files and output path
                var inputFiles = args.Take(args.Length - 1).ToList();
                var outputPath = args[args.Length - 1];

                // Verify that each input file exists
                foreach (var file in inputFiles)
                {
                    if (!File.Exists(file))
                    {
                        Console.WriteLine($"Error: Input file not found - {file}");
                        return;
                    }
                }

                // Load the first workbook – it will become the base workbook
                using (Workbook mergedWorkbook = new Workbook(inputFiles[0]))
                {
                    // Process remaining workbooks and copy their worksheets into the merged workbook
                    for (int i = 1; i < inputFiles.Count; i++)
                    {
                        string srcPath = inputFiles[i];
                        try
                        {
                            using (Workbook srcWorkbook = new Workbook(srcPath))
                            {
                                // Copy each worksheet from the source workbook by name
                                for (int wsIdx = 0; wsIdx < srcWorkbook.Worksheets.Count; wsIdx++)
                                {
                                    string sheetName = srcWorkbook.Worksheets[wsIdx].Name;
                                    mergedWorkbook.Worksheets.AddCopy(sheetName);
                                }
                            }
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to process source workbook '{srcPath}': {ex.Message}");
                            return;
                        }
                    }

                    // Determine the appropriate SaveFormat based on the output file extension
                    SaveFormat saveFormat = GetSaveFormatFromExtension(outputPath);

                    // Ensure the output directory exists
                    string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Save the merged workbook
                    mergedWorkbook.Save(outputPath, saveFormat);
                    Console.WriteLine($"Merged workbook saved successfully to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Returns the Aspose.Cells SaveFormat that matches a file extension.
        /// Defaults to Xlsx if the extension is unrecognized.
        /// </summary>
        private static SaveFormat GetSaveFormatFromExtension(string filePath)
        {
            string ext = Path.GetExtension(filePath).ToLowerInvariant();

            return ext switch
            {
                ".xls" => SaveFormat.Xlsx, // Fallback to Xlsx if Xls is unavailable
                ".xlsx" => SaveFormat.Xlsx,
                ".xlsm" => SaveFormat.Xlsm,
                ".xlsb" => SaveFormat.Xlsb,
                ".csv" => SaveFormat.Csv,
                ".pdf" => SaveFormat.Pdf,
                ".ods" => SaveFormat.Ods,
                ".html" => SaveFormat.Html,
                ".tif" => SaveFormat.Tiff,
                ".tiff" => SaveFormat.Tiff,
                ".png" => SaveFormat.Png,
                ".bmp" => SaveFormat.Bmp,
                ".svg" => SaveFormat.Svg,
                _ => SaveFormat.Xlsx,
            };
        }
    }
}