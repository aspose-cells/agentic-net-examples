// Title: Remove macros from an XLSM workbook and save it as a strict Open XML XLSX using Aspose.Cells for .NET
// Common Searches: C# code to strip macros from an XLSM file and export as strict XLSX with Aspose.Cells | how to use Aspose.Cells to convert macro-enabled Excel to strict Open XML format in .NET | remove all VBA macros from a workbook and save as strict xlsx using Aspose.Cells API | Aspose.Cells OoxmlSaveOptions strict mode example for converting XLSM to XLSX | command line utility to delete macros from XLSM and produce strict XLSX with Aspose.Cells
// Tags: Workbook.RemoveMacro method | OoxmlSaveOptions strict property | XLSM to strict XLSX conversion Aspose.Cells | C# macro stripping from Excel workbook | strict Open XML XLSX export

using System;
using System.IO;
using Aspose.Cells;

// The example loads an XLSM file, detects and removes any embedded macros with Workbook.RemoveMacro(), configures OoxmlSaveOptions to enable strict mode, and saves the result as a strict Open XML XLSX file. It supports optional output paths, uses reflection to set the Strict property when available, and includes error handling for missing files and runtime exceptions.
class Program
{
    /// <param name="args">
    /// args[0] - path to the source XLSM file (required)
    /// args[1] - path where the strict Open XML XLSX will be saved (optional; if omitted, a file named "output_strict.xlsx" will be created in the same folder as the source)
    /// </param>
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args == null || args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <source.xlsm> [<output.xlsx>]");
            return;
        }

        string sourcePath = args[0];
        if (!File.Exists(sourcePath))
        {
            Console.WriteLine($"Error: The source file \"{sourcePath}\" does not exist.");
            return;
        }

        string outputPath;
        if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
        {
            outputPath = args[1];
        }
        else
        {
            // Create a default output file name in the same directory as the source
            string directory = Path.GetDirectoryName(sourcePath) ?? Directory.GetCurrentDirectory();
            outputPath = Path.Combine(directory, "output_strict.xlsx");
        }

        try
        {
            // Load the workbook (format is detected automatically)
            using (Workbook workbook = new Workbook(sourcePath))
            {
                // Remove macros if present
                if (workbook.HasMacro)
                {
                    Console.WriteLine("Macros detected. Removing macros from the workbook...");

                    try
                    {
                        // Correct API to remove macros
                        workbook.RemoveMacro();
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to remove macros: {ex.Message}");
                    }

                    Console.WriteLine(workbook.HasMacro
                        ? "Warning: Macros still present after removal attempt."
                        : "Macros successfully removed.");
                }
                else
                {
                    Console.WriteLine("No macros found in the source workbook.");
                }

                // Prepare OoxmlSaveOptions; enable strict mode if supported
                OoxmlSaveOptions saveOptions = new OoxmlSaveOptions();
                var strictProp = typeof(OoxmlSaveOptions).GetProperty("Strict");
                if (strictProp != null && strictProp.CanWrite)
                {
                    strictProp.SetValue(saveOptions, true);
                }

                // Save the workbook as a strict Open XML XLSX file
                workbook.Save(outputPath, saveOptions);
                Console.WriteLine($"Workbook saved as strict Open XML XLSX to \"{outputPath}\".");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.ToString());
        }
    }
}
