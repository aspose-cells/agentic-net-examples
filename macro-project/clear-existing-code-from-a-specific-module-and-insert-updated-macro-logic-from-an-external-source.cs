// Title: Update a specific VBA module in an .xlsm workbook by clearing existing code and inserting new macro from a text file using Aspose.Cells for .NET (C#)
// Common Searches: C# how to replace VBA code in a specific module of an .xlsm file with Aspose.Cells | Aspose.Cells .NET clear existing macro in a workbook module and load new code from a text file | programmatically update VBA module content in a macro-enabled Excel workbook using Aspose.Cells | replace VBA module source code in Excel .xlsm using Aspose.Cells for .NET | load external VBA script into an existing module of an .xlsm workbook with Aspose.Cells C#
// Tags: replace VBA module code Aspose.Cells | clear existing VBA module Aspose.Cells | import VBA script from text file Aspose.Cells | modify macro-enabled workbook .xlsm Aspose.Cells | save workbook as Xlsm with updated VBA Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaUpdater
{
    // The C# program loads a macro‑enabled .xlsm workbook, finds the specified VBA module (case‑insensitive), clears its current code, reads new VBA source from an external text file, assigns the new code to the module, and saves the workbook (overwriting or to a new file) while preserving the macro‑enabled format using Aspose.Cells for .NET.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the input macro-enabled workbook (e.g., *.xlsm)
        /// args[1] - Name of the VBA module to update (case‑insensitive)
        /// args[2] - Path to the external file containing the new VBA code (plain text)
        /// args[3] - (Optional) Path for the output workbook. If omitted, the input file is overwritten.
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsVbaUpdater <inputWorkbook.xlsm> <moduleName> <newCodeFile.txt> [outputWorkbook.xlsm]");
                return;
            }

            string inputWorkbookPath = args[0];
            string targetModuleName = args[1];
            string newCodeFilePath = args[2];
            string outputWorkbookPath = args.Length >= 4 ? args[3] : inputWorkbookPath;

            try
            {
                // Validate input workbook
                if (!File.Exists(inputWorkbookPath))
                    throw new FileNotFoundException($"Input workbook not found: {inputWorkbookPath}");

                // Validate new code file
                if (!File.Exists(newCodeFilePath))
                    throw new FileNotFoundException($"VBA code file not found: {newCodeFilePath}");

                // Load the workbook
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Ensure the workbook has a VBA project (must be macro‑enabled)
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                    throw new InvalidOperationException("The workbook does not contain a VBA project. Ensure it is a macro‑enabled file (*.xlsm).");

                // Locate the target module (case‑insensitive search)
                VbaModule targetModule = null;
                foreach (VbaModule module in vbaProject.Modules)
                {
                    if (string.Equals(module.Name, targetModuleName, StringComparison.OrdinalIgnoreCase))
                    {
                        targetModule = module;
                        break;
                    }
                }

                if (targetModule == null)
                    throw new InvalidOperationException($"VBA module named '{targetModuleName}' was not found in the workbook.");

                // Clear existing code
                targetModule.Codes = string.Empty;

                // Read new VBA code from external file
                string newVbaCode = File.ReadAllText(newCodeFilePath);

                // Insert the new code
                targetModule.Codes = newVbaCode;

                // Save the workbook (preserve macro‑enabled format)
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsm);

                Console.WriteLine($"Successfully updated module '{targetModuleName}'.");
                Console.WriteLine($"Input workbook : {inputWorkbookPath}");
                Console.WriteLine($"Output workbook: {outputWorkbookPath}");
                Console.WriteLine($"New code source: {newCodeFilePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while updating the VBA module:");
                Console.WriteLine(ex.Message);
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
