// Title: Validate VBA modules for a Sub Main entry point before saving a macro‑enabled workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to ensure each VBA module has a Sub Main before saving | check for Sub Main procedure in Excel macro workbook using Aspose.Cells .NET | validate VBA modules in .xlsm file with Aspose.Cells C# example | detect missing Sub Main in VBA modules of a macro‑enabled workbook programmatically | Aspose.Cells VbaProject module validation for entry point Sub Main
// Tags: Aspose.Cells VBA module validation C# | macro workbook Sub Main detection | VbaProject entry point verification | validate .xlsm VBA modules Aspose.Cells | programmatic VBA module inspection .NET

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaValidation
{
    // The example loads an existing macro‑enabled workbook or creates a new one, iterates through its VBA modules (excluding document modules), and uses a case‑insensitive regular expression to verify that each module contains a Sub Main procedure. If any module lacks this entry point, an InvalidOperationException is thrown; otherwise the workbook is saved to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsm";
            string outputPath = args.Length > 1 ? args[1] : "validated_output.xlsm";

            try
            {
                // Ensure the Aspose.Cells license is set if you have one.
                // License license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // Load or create a workbook that contains a VBA project.
                Workbook workbook = LoadOrCreateMacroWorkbook(inputPath);

                // Validate each added VBA module for a Sub Main entry point.
                ValidateModulesContainSubMain(workbook);

                // All modules passed validation – save the workbook.
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        private static Workbook LoadOrCreateMacroWorkbook(string path)
        {
            if (File.Exists(path))
            {
                Console.WriteLine($"Loading existing workbook \"{path}\".");
                return new Workbook(path);
            }

            Console.WriteLine($"File \"{path}\" not found. Creating a new macro‑enabled workbook.");
            // Create an empty workbook and immediately save as .xlsm to instantiate a VBA project.
            Workbook wb = new Workbook();
            string tempPath = Path.GetTempFileName().Replace(".tmp", ".xlsm");
            wb.Save(tempPath, SaveFormat.Xlsm);
            wb = new Workbook(tempPath);
            File.Delete(tempPath);
            return wb;
        }

        /// <summary>
        /// Checks every non‑document VBA module in the workbook's VBA project for a Sub Main procedure.
        /// Throws an exception if any such module does not contain it.
        /// </summary>
        private static void ValidateModulesContainSubMain(Workbook workbook)
        {
            VbaProject vbaProject = workbook.VbaProject;
            if (vbaProject == null)
                throw new InvalidOperationException("The workbook does not contain a VBA project.");

            VbaModuleCollection modules = vbaProject.Modules;
            if (modules == null || modules.Count == 0)
            {
                Console.WriteLine("No VBA modules found. Nothing to validate.");
                return;
            }

            Console.WriteLine($"Validating {modules.Count} VBA module(s) for a Sub Main entry point.");

            // Regular expression to detect a Sub named Main (case‑insensitive, allowing whitespace).
            Regex subMainRegex = new Regex(@"\bSub\s+Main\b", RegexOptions.IgnoreCase);

            for (int i = 0; i < modules.Count; i++)
            {
                VbaModule module = modules[i];

                // Skip document modules (e.g., ThisWorkbook) as they typically do not contain Sub Main.
                if (module.Type == VbaModuleType.Document)
                {
                    Console.WriteLine($"Skipping document module \"{module.Name}\".");
                    continue;
                }

                string code = module.Codes ?? string.Empty;

                if (!subMainRegex.IsMatch(code))
                {
                    string message = $"Module \"{module.Name}\" (type: {module.Type}) does not contain a Sub Main entry point.";
                    Console.WriteLine(message);
                    throw new InvalidOperationException(message);
                }
                else
                {
                    Console.WriteLine($"Module \"{module.Name}\" passed validation.");
                }
            }
        }
    }
}
