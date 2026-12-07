// Title: Serialize VBA project modules (names, types, code) to a JSON report using Aspose.Cells for .NET (C#)
// Common Searches: how to extract VBA module code from .xlsm using Aspose.Cells C# | C# Aspose.Cells serialize VBA project to JSON file | save macro-enabled workbook VBA modules as JSON with Aspose.Cells | Aspose.Cells VbaProject export module list to JSON in .NET | generate JSON report of VBA modules from Excel workbook using C#
// Tags: Aspose.Cells VBA project to JSON | export VBA modules C# Aspose.Cells | macro-enabled workbook VBA extraction JSON | VbaProject module list serialization | C# generate JSON from Excel VBA code

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaProjectSerializer
{
    // The example loads a macro‑enabled Excel workbook with Aspose.Cells, accesses its VbaProject, iterates through each VbaModule to collect the module name, type, and source code, builds a structured object containing the workbook name and module details, serializes this object to indented JSON, creates the output directory if needed, and writes the JSON report to the specified file path while handling errors.
    public class ModuleInfo
    {
        public string Name { get; set; }
        public string Type { get; set; }
        public string Codes { get; set; }
    }

    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the input Excel file (must be macro‑enabled, e.g., .xlsm or .xlsb).<br/>
        /// args[1] - Path where the JSON report will be saved.
        /// </param>
        static void Main(string[] args)
        {
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: VbaProjectSerializer <input_excel_path> <output_json_path>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file does not exist: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook. Aspose.Cells automatically loads the VBA project if present.
                Workbook workbook = new Workbook(inputPath);

                // Access the VBA project. If the workbook does not contain a VBA project,
                // the property will still return a VbaProject instance but Modules.Count will be 0.
                VbaProject vbaProject = workbook.VbaProject;

                List<ModuleInfo> modulesInfo = new List<ModuleInfo>();

                foreach (VbaModule module in vbaProject.Modules)
                {
                    // Some modules may be locked for view; their code will be empty.
                    string code = module.Codes ?? string.Empty;

                    modulesInfo.Add(new ModuleInfo
                    {
                        Name = module.Name,
                        Type = module.Type.ToString(),
                        Codes = code
                    });
                }

                // Prepare the final JSON structure.
                var report = new
                {
                    Workbook = Path.GetFileName(inputPath),
                    VbaProject = new
                    {
                        Modules = modulesInfo
                    }
                };

                // Serialize with indented formatting for readability.
                var jsonOptions = new JsonSerializerOptions
                {
                    WriteIndented = true
                };
                string json = JsonSerializer.Serialize(report, jsonOptions);

                // Ensure the directory for the output file exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                File.WriteAllText(outputPath, json);
                Console.WriteLine($"VBA project serialized successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output the full exception details.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
