// Title: Programmatically replace a VBA function and save the workbook as a macro‑enabled .xlsm file using Aspose.Cells for .NET
// Common Searches: C# replace specific VBA function in Excel workbook with Aspose.Cells and save as .xlsm | How to modify VBA module code using the Aspose.Cells .NET API | Save workbook as macro‑enabled file after updating VBA project with Aspose.Cells | Aspose.Cells replace AddNumbers function in a VBA module programmatically | Create temporary .xlsm to enable VBA project when using Aspose.Cells
// Tags: replace VBA function Aspose.Cells .NET | save workbook as macro-enabled xlsm Aspose.Cells | modify VbaProject modules C# | optimize VBA code programmatically Aspose.Cells | temporary xlsm conversion for VBA project Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaOptimizer
{
    // The example loads an Excel workbook, ensures a VBA project exists by temporarily saving as .xlsm if necessary, accesses the first VBA module, replaces or appends the AddNumbers function with an optimized implementation, updates the module's code, and finally saves the workbook as a macro‑enabled .xlsm file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsVbaOptimizer.exe <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (it may be .xls, .xlsx, .xlsm, etc.)
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook has a VBA project.
                // If the workbook was not originally macro‑enabled, Aspose.Cells creates a VbaProject
                // only after the workbook is saved as a macro‑enabled format.
                if (workbook.VbaProject == null || workbook.VbaProject.Modules.Count == 0)
                {
                    Console.WriteLine("No VBA project detected. Converting workbook to macro‑enabled format to create a VBA project.");
                    // Save temporarily as .xlsm to create the VBA container, then reload.
                    string tempPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsm");
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    File.Delete(tempPath);
                }

                // Get the VBA project
                VbaProject vbaProject = workbook.VbaProject;

                // Choose the module to modify.
                // For this example we modify the first module (index 0). Adjust as needed.
                if (vbaProject.Modules.Count == 0)
                {
                    // If there are still no modules, create a new standard module.
                    int newIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "OptimizedModule");
                    Console.WriteLine($"Created new VBA module \"OptimizedModule\" at index {newIndex}.");
                }

                // Use the first module for replacement
                VbaModule targetModule = vbaProject.Modules[0];
                Console.WriteLine($"Modifying VBA module \"{targetModule.Name}\" (type: {targetModule.Type}).");

                // Original code (for reference/debugging)
                string originalCode = targetModule.Codes ?? string.Empty;
                Console.WriteLine("Original VBA code (first 200 chars):");
                Console.WriteLine(originalCode.Length > 200 ? originalCode.Substring(0, 200) + "..." : originalCode);

                // Define the function name we want to replace and the optimized implementation.
                const string functionNameToReplace = "Function AddNumbers";
                const string optimizedFunctionCode =
@"Function AddNumbers(a As Double, b As Double) As Double
    ' Optimized implementation using direct addition without intermediate variables
    AddNumbers = a + b
End Function";

                // Perform replacement. If the function does not exist, we simply append it.
                string updatedCode;
                if (originalCode.Contains(functionNameToReplace, StringComparison.OrdinalIgnoreCase))
                {
                    // Simple replace of the whole function block.
                    // This naive approach assumes the original function ends with "End Function".
                    int startIdx = originalCode.IndexOf(functionNameToReplace, StringComparison.OrdinalIgnoreCase);
                    int endIdx = originalCode.IndexOf("End Function", startIdx, StringComparison.OrdinalIgnoreCase);
                    if (endIdx != -1)
                    {
                        endIdx += "End Function".Length;
                        string before = originalCode.Substring(0, startIdx);
                        string after = originalCode.Substring(endIdx);
                        updatedCode = before + optimizedFunctionCode + Environment.NewLine + after;
                        Console.WriteLine($"Replaced existing function \"{functionNameToReplace}\" with optimized version.");
                    }
                    else
                    {
                        // Fallback: append the optimized function.
                        updatedCode = originalCode + Environment.NewLine + optimizedFunctionCode;
                        Console.WriteLine($"Could not locate end of function. Appended optimized function.");
                    }
                }
                else
                {
                    // Append the optimized function if it does not exist.
                    updatedCode = originalCode + Environment.NewLine + optimizedFunctionCode;
                    Console.WriteLine($"Function \"{functionNameToReplace}\" not found. Appended optimized version.");
                }

                // Assign the new code back to the module.
                targetModule.Codes = updatedCode;

                // Optional: verify the change
                Console.WriteLine("Updated VBA code (first 200 chars):");
                Console.WriteLine(updatedCode.Length > 200 ? updatedCode.Substring(0, 200) + "..." : updatedCode);

                // Save the workbook as macro‑enabled (.xlsm)
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved successfully as macro‑enabled file: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
