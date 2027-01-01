using System;
using System.IO;
using Aspose.Cells;

namespace ApplyZoomAndSaveSeparateXls
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ApplyZoomAndSaveSeparateXls <inputWorkbookPath> [outputDirectory]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            string outputDir = args.Length > 1
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(inputPath) ?? string.Empty, "ZoomedSheets");

            try
            {
                Directory.CreateDirectory(outputDir);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating output directory \"{outputDir}\": {ex.Message}");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(inputPath);

                // Iterate through each worksheet in the source workbook
                for (int i = 0; i < sourceWorkbook.Worksheets.Count; i++)
                {
                    try
                    {
                        Worksheet sourceSheet = sourceWorkbook.Worksheets[i];

                        // Create a new workbook that will contain only the current worksheet
                        Workbook singleSheetWorkbook = new Workbook();

                        // Remove the default empty sheet that comes with a new workbook
                        singleSheetWorkbook.Worksheets.Clear();

                        // Copy the source worksheet into the new workbook (using sheet name for compatibility)
                        int newIndex = singleSheetWorkbook.Worksheets.AddCopy(sourceSheet.Name);
                        Worksheet newSheet = singleSheetWorkbook.Worksheets[newIndex];

                        // Apply 120% zoom
                        newSheet.Zoom = 120;

                        // Prepare save options for XLS format
                        XlsSaveOptions saveOptions = new XlsSaveOptions();

                        // Build output file name (ensure it is a valid file name)
                        string safeSheetName = MakeFileSystemSafeName(newSheet.Name);
                        string outputPath = Path.Combine(outputDir, $"{safeSheetName}.xls");

                        // Save the workbook as XLS
                        singleSheetWorkbook.Save(outputPath, saveOptions);

                        Console.WriteLine($"Saved worksheet \"{sourceSheet.Name}\" as \"{outputPath}\" with 120% zoom.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing worksheet index {i}: {ex.Message}");
                    }
                }

                Console.WriteLine("All worksheets processed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Replaces characters that are invalid in file names with an underscore.
        /// </summary>
        private static string MakeFileSystemSafeName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}