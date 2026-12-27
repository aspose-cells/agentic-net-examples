using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLoadOptionsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output files.
            // Ensure that the input file exists and contains VBA macros (e.g., .xlsm).
            string inputPath = "input_with_macros.xlsm";
            string outputPath = "output_without_macros.xlsx";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Create LoadOptions. In this version of Aspose.Cells the VBA project
                // can be omitted automatically when saving to a format that does not support macros.
                LoadOptions loadOptions = new LoadOptions();

                // Load the workbook with the specified options.
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // Verify whether any VBA project was loaded.
                bool macrosPresent = false;
                if (workbook.VbaProject != null && workbook.VbaProject.Modules != null && workbook.VbaProject.Modules.Count > 0)
                {
                    macrosPresent = true;
                }

                Console.WriteLine("=== VBA Loading Verification ===");
                if (macrosPresent)
                {
                    Console.WriteLine("Warning: VBA macros were loaded.");
                }
                else
                {
                    Console.WriteLine("Success: No VBA macros were loaded (VbaProject is null or empty).");
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook to a format that does not support macros.
                // The macros will be stripped during the save operation.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved without macros to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}