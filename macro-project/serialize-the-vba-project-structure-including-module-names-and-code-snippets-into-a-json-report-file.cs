// Title: How to serialize VBA project modules and code from an .xlsm workbook into a JSON report using Aspose.Cells for .NET
// Common Searches: asp.net c# extract vba modules from macro-enabled workbook and save as json | using aspose.cells to list vba module names and source code in a json file | generate json report of vba project structure from .xlsm using aspose.cells | c# program to export vba project modules to json with aspose.cells | handle missing vba project when exporting to json with aspose.cells | save vba module code snippets to json using aspose.cells vbaapi
// Tags: serialize vba project to json using aspose.cells | enumerate vba modules from xlsm workbook c# | aspose.cells vba module extraction | c# generate json from vba modules | json report generation for macro-enabled workbook

using System;
using System.IO;
using System.Collections.Generic;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaProjectSerializer
{
    // The example loads a macro‑enabled .xlsm workbook, obtains its VbaProject (creating a temporary workbook if none exists), iterates through each VbaModule to capture the module name, type, and source code, and builds a JSON report containing workbook name, generation timestamp, module count, and the collected modules. The report is written to a user‑specified or default "VbaProjectReport.json" file, with path handling, output directory creation, and temporary file cleanup.
    class Program
    {
        static int Main(string[] args)
        {
            // Determine input file path
            string inputPath = null;
            if (args.Length >= 1)
            {
                inputPath = args[0];
            }
            else
            {
                // Fallback to a default file name in the current directory
                const string defaultFileName = "input.xlsm";
                string defaultPath = Path.Combine(Directory.GetCurrentDirectory(), defaultFileName);
                if (File.Exists(defaultPath))
                {
                    inputPath = defaultPath;
                    Console.WriteLine($"No argument supplied. Using default input file: \"{defaultFileName}\"");
                }
                else
                {
                    Console.WriteLine("Error: No input file specified.");
                    Console.WriteLine("Usage: VbaProjectSerializer.exe <inputExcelPath> [outputJsonPath]");
                    return 1;
                }
            }

            // Verify input file existence
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return 1;
            }

            // Determine output file path
            string outputPath;
            if (args.Length >= 2)
            {
                outputPath = args[1];
            }
            else
            {
                string directory = Path.GetDirectoryName(Path.GetFullPath(inputPath));
                outputPath = Path.Combine(directory, "VbaProjectReport.json");
            }

            // Ensure output directory exists
            try
            {
                string outDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine($"Failed to create output directory: {dirEx.Message}");
                return 1;
            }

            string tempPath = null;
            try
            {
                // Load the workbook (auto-detect format)
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook has a VBA project.
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("No VBA project found. Creating a temporary macro-enabled workbook to obtain a VbaProject instance.");
                    tempPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsm");
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    vbaProject = workbook.VbaProject;
                }

                // Collect module information
                var modulesInfo = new List<Dictionary<string, object>>();
                if (vbaProject?.Modules != null)
                {
                    foreach (VbaModule module in vbaProject.Modules)
                    {
                        var moduleData = new Dictionary<string, object>
                        {
                            { "Name", module.Name },
                            { "Type", module.Type.ToString() },
                            { "Codes", module.Codes ?? string.Empty }
                        };
                        modulesInfo.Add(moduleData);
                    }
                }

                // Build report object
                var report = new
                {
                    Workbook = Path.GetFileName(inputPath),
                    GeneratedOn = DateTime.UtcNow,
                    ModuleCount = modulesInfo.Count,
                    Modules = modulesInfo
                };

                // Serialize to JSON
                var jsonOptions = new JsonSerializerOptions { WriteIndented = true };
                string json = JsonSerializer.Serialize(report, jsonOptions);

                // Write JSON to file
                File.WriteAllText(outputPath, json);
                Console.WriteLine($"VBA project structure successfully serialized to \"{outputPath}\".");
                return 0;
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                return 1;
            }
            finally
            {
                // Clean up temporary file if it was created
                if (!string.IsNullOrEmpty(tempPath) && File.Exists(tempPath))
                {
                    try
                    {
                        File.Delete(tempPath);
                    }
                    catch
                    {
                        // Suppress any exception during cleanup
                    }
                }
            }
        }
    }
}
