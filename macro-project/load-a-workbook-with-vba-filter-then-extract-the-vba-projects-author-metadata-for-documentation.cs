// Title: Extract VBA project author and module details from an .xlsm workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# read VBA project author from a macro‑enabled Excel file with Aspose.Cells | Aspose.Cells .NET retrieve VBA module names and types from an .xlsm workbook | Get built‑in document property Author of a macro workbook using Aspose.Cells C# | Check if a VBA project is signed or protected when loading .xlsm with Aspose.Cells | Save a copy of an .xlsm workbook while preserving VBA macros using Aspose.Cells
// Tags: extract vba project author Aspose.Cells | list vba modules Aspose.Cells .xlsm | read built‑in author property Aspose.Cells | save workbook preserving vba Aspose.Cells | detect vba project signed status Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaAuthorExtract
{
    // The example loads a macro‑enabled .xlsm workbook with Aspose.Cells for .NET, accesses its VbaProject, reads the Author value from the built‑in document properties, displays project metadata (name, signed/protected flags, module count), enumerates each VBA module with its name and type, and finally saves a copy of the workbook while keeping all macros intact.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook (must be a macro‑enabled file, e.g., .xlsm)
            string inputPath = "SampleWithVba.xlsm";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook (VBA project will be loaded automatically for .xlsm files)
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook '{Path.GetFileName(inputPath)}' loaded successfully.");

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("No VBA project found in the workbook.");
                }
                else
                {
                    // Extract author metadata from built‑in document properties
                    string author = "Unknown";
                    try
                    {
                        var authorProp = workbook.BuiltInDocumentProperties["Author"];
                        if (authorProp != null && authorProp.Value != null)
                        {
                            author = authorProp.Value.ToString();
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Unable to read built‑in Author property: {ex.Message}");
                    }

                    Console.WriteLine($"VBA Project Name   : {vbaProject.Name}");
                    Console.WriteLine($"VBA Project Author : {author}");
                    Console.WriteLine($"Is Signed          : {vbaProject.IsSigned}");
                    Console.WriteLine($"Is Protected       : {vbaProject.IsProtected}");
                    Console.WriteLine($"Is Locked for View: {vbaProject.IsLockedForView}");
                    Console.WriteLine($"Number of Modules  : {vbaProject.Modules.Count}");

                    // List module names and types
                    for (int i = 0; i < vbaProject.Modules.Count; i++)
                    {
                        VbaModule module = vbaProject.Modules[i];
                        Console.WriteLine($"  Module {i}: Name = {module.Name}, Type = {module.Type}");
                    }
                }

                // Optionally, save a copy of the workbook (preserving VBA) to demonstrate that it remains intact
                string outputPath = "CopyWithVba.xlsm";
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
