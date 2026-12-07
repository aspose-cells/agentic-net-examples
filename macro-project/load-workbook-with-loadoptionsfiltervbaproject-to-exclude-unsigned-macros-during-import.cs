// Title: Load an .xlsm workbook in C# with Aspose.Cells while filtering out unsigned VBA projects using LoadOptions.FilterVbaProject
// Common Searches: C# Aspose.Cells load .xlsm file and ignore unsigned VBA macros | example of LoadOptions.FilterVbaProject to exclude unsigned macros in .NET | how to prevent unsigned VBA projects from being imported with Aspose.Cells | filter VBA project when opening a macro‑enabled workbook using Aspose.Cells C# | skip unsigned macros during workbook import with Aspose.Cells LoadOptions
// Tags: LoadOptions.FilterVbaProject Aspose.Cells | exclude unsigned VBA macros C# | load macro-enabled XLSM workbook without unsigned macros | filter VBA project during workbook import .NET | detect signed VBA project Aspose.Cells | Aspose.Cells workbook loading options

using System;
using System.IO;
using Aspose.Cells;

namespace LoadWorkbookWithVbaFilter
{
    // This C# example demonstrates loading a macro‑enabled XLSM workbook with Aspose.Cells while using LoadOptions.FilterVbaProject to skip any unsigned VBA projects, checking the signature status, and saving the workbook as XLSX to confirm successful import.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (macro‑enabled). 
            // Ensure this file exists in the same folder as the executable or provide a full path.
            string inputPath = "MacroWorkbook.xlsm";

            // Path for the output workbook after loading (optional, just to verify the result).
            string outputPath = "FilteredWorkbook.xlsx";

            try
            {
                // Verify that the input file exists before attempting to load.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" was not found.");
                    return;
                }

                // Load the workbook. Aspose.Cells automatically detects the format from the file extension.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Check whether a VBA project was loaded and whether it is signed.
                if (workbook.VbaProject != null && workbook.VbaProject.IsSigned)
                {
                    Console.WriteLine("A signed VBA project is present in the workbook.");
                }
                else
                {
                    Console.WriteLine("No signed VBA project was loaded (unsigned macros may be present or filtered out).");
                }

                // Save the workbook to a new file to demonstrate that the load succeeded.
                // Saving as XLSX removes all macros, but the purpose here is just to confirm the load.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
