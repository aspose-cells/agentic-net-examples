// Title: Export VBA modules from Excel workbooks to individual .bas files using Aspose.Cells for .NET
// Common Searches: how to extract VBA modules from xlsm files with Aspose.Cells in C# | C# code to save each VBA module as a separate .bas file for version control | batch export VBA code from multiple macro-enabled Excel workbooks using Aspose.Cells | write VBA module source to UTF-8 .bas files with Aspose.Cells .NET library | sanitize workbook and module names when exporting VBA code in C# | Aspose.Cells example for exporting VBA project modules to files
// Tags: Aspose.Cells VBA module extraction | C# write VBA modules to .bas files | process macro-enabled Excel workbooks Aspose.Cells | file name sanitization for VBA export | batch export VBA project modules .NET | UTF-8 encoding for VBA .bas files

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The sample scans an input folder for macro‑enabled Excel files (.xlsm, .xlsb, .xls), loads each workbook with Aspose.Cells, checks for an embedded VBA project, iterates through its modules, and writes the source of each non‑empty module to a UTF‑8 .bas file named "WorkbookName_ModuleName.bas" in an output folder. File names are sanitized to avoid invalid characters, and the program reports the number of workbooks processed and modules exported, facilitating version‑control tracking of VBA code.
class Program
{
    static void Main(string[] args)
    {
        // Resolve input and output directories
        string exeDir = AppDomain.CurrentDomain.BaseDirectory;
        string inputFolder = args.Length > 0 ? args[0] : Path.Combine(exeDir, "Input");
        string outputFolder = args.Length > 1 ? args[1] : Path.Combine(exeDir, "Output");

        if (!Directory.Exists(inputFolder))
        {
            Console.WriteLine($"Input folder does not exist: {inputFolder}");
            return;
        }

        Directory.CreateDirectory(outputFolder);
        Console.WriteLine($"Scanning for workbooks in: {inputFolder}");
        Console.WriteLine($"Exported .bas files will be placed in: {outputFolder}");
        Console.WriteLine();

        // Process each Excel file that can contain VBA (xlsm, xlsb, xls)
        string[] extensions = new[] { ".xlsm", ".xlsb", ".xls" };
        string[] workbookFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.AllDirectories);
        int processedWorkbooks = 0;
        int exportedModules = 0;

        foreach (string filePath in workbookFiles)
        {
            if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                continue; // skip non‑Excel files

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"File not found (skipped): {filePath}");
                continue;
            }

            try
            {
                Console.WriteLine($"Loading workbook: {Path.GetFileName(filePath)}");

                // Load workbook; Aspose.Cells automatically preserves VBA for macro‑enabled formats
                Workbook workbook = new Workbook(filePath);

                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("  No VBA project found. Skipping.");
                    continue;
                }

                VbaModuleCollection modules = vbaProject.Modules;
                if (modules == null || modules.Count == 0)
                {
                    Console.WriteLine("  VBA project contains no modules. Skipping.");
                    continue;
                }

                foreach (VbaModule module in modules)
                {
                    string code = module.Codes;
                    if (string.IsNullOrEmpty(code))
                    {
                        Console.WriteLine($"  Module '{module.Name}' has no source code. Skipping.");
                        continue;
                    }

                    // Build a safe file name: WorkbookName_ModuleName.bas
                    string safeModuleName = MakeFileSystemSafe(module.Name);
                    string safeWorkbookName = MakeFileSystemSafe(Path.GetFileNameWithoutExtension(filePath));
                    string basFileName = $"{safeWorkbookName}_{safeModuleName}.bas";
                    string basFilePath = Path.Combine(outputFolder, basFileName);

                    try
                    {
                        // Write the code using UTF‑8 (most VBA code is ASCII/UTF‑8 compatible)
                        File.WriteAllText(basFilePath, code, System.Text.Encoding.UTF8);
                        Console.WriteLine($"  Exported module '{module.Name}' to '{basFileName}'");
                        exportedModules++;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Failed to write module '{module.Name}': {ex.Message}");
                    }
                }

                processedWorkbooks++;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  Error processing '{Path.GetFileName(filePath)}': {ex.Message}");
            }

            Console.WriteLine();
        }

        Console.WriteLine("=== Summary ===");
        Console.WriteLine($"Workbooks examined : {processedWorkbooks}");
        Console.WriteLine($"Modules exported   : {exportedModules}");
        Console.WriteLine("Operation completed.");
    }

    private static string MakeFileSystemSafe(string name)
    {
        foreach (char c in Path.GetInvalidFileNameChars())
        {
            name = name.Replace(c, '_');
        }
        return name;
    }
}
