// Title: How to retrieve a VBA project and list its modules from a macro‑enabled .xlsm workbook using Aspose.Cells for .NET (C#)
// Common Searches: asp.net retrieve VBA project from .xlsm workbook with Aspose.Cells | list VBA modules in a macro‑enabled Excel file using Aspose.Cells C# | detect missing VBA project and create temporary macro‑enabled workbook with Aspose.Cells | programmatically validate VBA project password in C# using Aspose.Cells | extract VBA module source code from an Excel macro workbook via Aspose.Cells
// Tags: Aspose.Cells VBA project extraction C# | load macro‑enabled workbook Aspose.Cells | enumerate VBA modules Aspose.Cells | VBA project password validation Aspose.Cells | temporary xlsm generation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaProjectDemo
{
    // The example loads a workbook (default sample.xlsm or a user‑specified path), ensures it contains a VBA project by saving and reloading it as a macro‑enabled .xlsm file when necessary, retrieves the VbaProject object, displays its properties, iterates through all VBA modules to show names, types, and code, optionally validates a password for protected projects, and cleans up temporary files and resources.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file to load.
            // If a path is supplied as a command‑line argument it will be used,
            // otherwise a default file name "sample.xlsm" in the current directory is expected.
            string workbookPath = args.Length > 0 ? args[0] : "sample.xlsm";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File \"{workbookPath}\" does not exist.");
                return;
            }

            // Load the workbook. Aspose.Cells will throw if the file format is unsupported.
            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{workbookPath}\": {ex.Message}");
                return;
            }

            // Ensure the workbook actually contains a VBA project.
            // For non‑macro workbooks the VbaProject property returns null.
            // In that case we create a temporary macro‑enabled workbook,
            // save it as .xlsm, reload it and delete the temporary file.
            if (workbook.VbaProject == null)
            {
                Console.WriteLine("The loaded workbook does not contain a VBA project. Creating a temporary macro‑enabled workbook...");

                string tempPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsm");
                try
                {
                    // Save as macro‑enabled format to force creation of a VBA container.
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook.Dispose();

                    // Reload the newly created file which now has a VbaProject.
                    workbook = new Workbook(tempPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create temporary macro‑enabled workbook: {ex.Message}");
                    return;
                }
                finally
                {
                    // Clean up the temporary file if it exists.
                    if (File.Exists(tempPath))
                    {
                        try { File.Delete(tempPath); } catch { /* ignore */ }
                    }
                }

                if (workbook.VbaProject == null)
                {
                    Console.WriteLine("Unable to obtain a VBA project after creating a macro‑enabled workbook.");
                    return;
                }
            }

            // Retrieve the VBA project.
            VbaProject vbaProject = workbook.VbaProject;

            // Output basic information about the VBA project.
            Console.WriteLine("=== VBA Project Information ===");
            Console.WriteLine($"Project Name          : {vbaProject.Name}");
            Console.WriteLine($"Is Signed             : {vbaProject.IsSigned}");
            Console.WriteLine($"Is Protected          : {vbaProject.IsProtected}");
            Console.WriteLine($"Is Locked For Viewing : {vbaProject.IsLockedForView}");
            Console.WriteLine($"Is Valid Signed       : {vbaProject.IsValidSigned}");
            Console.WriteLine();

            // List all modules contained in the project.
            Console.WriteLine("=== VBA Modules ===");
            VbaModuleCollection modules = vbaProject.Modules;
            if (modules.Count == 0)
            {
                Console.WriteLine("No modules found in the VBA project.");
            }
            else
            {
                for (int i = 0; i < modules.Count; i++)
                {
                    VbaModule module = modules[i];
                    Console.WriteLine($"Module #{i + 1}");
                    Console.WriteLine($"  Name : {module.Name}");
                    Console.WriteLine($"  Type : {module.Type}");
                    Console.WriteLine("  Code:");
                    Console.WriteLine(string.IsNullOrEmpty(module.Codes) ? "    <empty>" : IndentLines(module.Codes, "    "));
                    Console.WriteLine();
                }
            }

            // Demonstrate password validation if the project is protected.
            if (vbaProject.IsProtected)
            {
                Console.Write("Enter VBA project password for validation (or press Enter to skip): ");
                string pwd = Console.ReadLine();
                if (!string.IsNullOrEmpty(pwd))
                {
                    bool valid = vbaProject.ValidatePassword(pwd);
                    Console.WriteLine($"Password validation result: {valid}");
                }
            }

            // Clean up.
            workbook.Dispose();
        }

        private static string IndentLines(string text, string indent)
        {
            if (string.IsNullOrEmpty(text))
                return string.Empty;

            string[] lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
            for (int i = 0; i < lines.Length; i++)
            {
                lines[i] = indent + lines[i];
            }
            return string.Join(Environment.NewLine, lines);
        }
    }
}
