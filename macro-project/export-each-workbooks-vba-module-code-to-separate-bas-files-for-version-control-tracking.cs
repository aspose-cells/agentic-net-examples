using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaExportTool
{
    class Program
    {
        /// <summary>
        /// Exports VBA module source code from each workbook in the specified input directory
        /// to separate .bas files in the output directory.
        /// Usage: VbaExportTool.exe <inputFolder> <outputFolder>
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Incorrect arguments.");
                Console.WriteLine("Usage: VbaExportTool.exe <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create output folder '{outputFolder}': {ex.Message}");
                return;
            }

            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            int processedCount = 0;
            foreach (string filePath in workbookFiles)
            {
                string extension = Path.GetExtension(filePath).ToLowerInvariant();
                // Process only Excel formats that can contain VBA projects
                if (extension != ".xlsm" && extension != ".xlsb" && extension != ".xls")
                {
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing workbook: {Path.GetFileName(filePath)}");
                    Workbook workbook = new Workbook(filePath);

                    // Ensure the workbook actually has a VBA project
                    VbaProject vbaProject = workbook.VbaProject;
                    if (vbaProject == null || vbaProject.Modules == null || vbaProject.Modules.Count == 0)
                    {
                        Console.WriteLine("  No VBA project or modules found.");
                        continue;
                    }

                    VbaModuleCollection modules = vbaProject.Modules;
                    for (int i = 0; i < modules.Count; i++)
                    {
                        VbaModule module = modules[i];
                        string moduleName = module.Name ?? $"Module{i}";
                        string moduleCode = module.Codes ?? string.Empty;

                        // Sanitize file name components
                        string safeWorkbookName = Path.GetFileNameWithoutExtension(filePath)
                            .Replace(Path.GetInvalidFileNameChars(), '_');
                        string safeModuleName = moduleName.Replace(Path.GetInvalidFileNameChars(), '_');

                        string outputFileName = $"{safeWorkbookName}_{safeModuleName}.bas";
                        string outputPath = Path.Combine(outputFolder, outputFileName);

                        File.WriteAllText(outputPath, moduleCode);
                        Console.WriteLine($"  Exported module '{moduleName}' to '{outputFileName}'.");
                    }

                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing '{Path.GetFileName(filePath)}': {ex.Message}");
                }
            }

            Console.WriteLine($"Finished. Processed {processedCount} workbook(s). Exported VBA modules are located in: {outputFolder}");
        }
    }

    /// <summary>
    /// Extension helper to replace invalid filename characters.
    /// </summary>
    static class StringExtensions
    {
        public static string Replace(this string input, char[] chars, char replacement)
        {
            foreach (char c in chars)
            {
                input = input.Replace(c, replacement);
            }
            return input;
        }
    }
}