// Title: Check VBA project protection with VbaProject.IsProtected before modifying modules using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells check if VBA project is protected before adding modules | How to use VbaProject.IsProtected property in Aspose.Cells .NET | Create or load a macro-enabled workbook and verify VBA protection with Aspose.Cells | Prevent modifications to a protected VBA project using Aspose.Cells in C# | Add a standard module to an unprotected VBA project with Aspose.Cells for .NET
// Tags: VbaProject.IsProtected usage Aspose.Cells | insert procedural module into unprotected VBA project Aspose.Cells | create macro-enabled Xlsm workbook Aspose.Cells | initialize VBA project in workbook Aspose.Cells | detect protected VBA project before editing Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaProjectProtectionCheck
{
    // The example loads a workbook (creating a new Xlsm file if missing), ensures a VBA project exists, checks its protection status via VbaProject.IsProtected, and only when the project is not protected adds a new standard module with a simple macro before saving the modified workbook to the desktop, handling errors and resource cleanup.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path.
            // If a path is supplied as a command‑line argument, use it; otherwise use a default file.
            string inputPath = args.Length > 0 ? args[0] : "sample.xlsm";

            // Ensure the file exists. If it does not, create a new macro‑enabled workbook.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"File \"{inputPath}\" not found. Creating a new macro‑enabled workbook.");

                // Create an empty workbook and save it as a macro‑enabled file (Xlsm).
                Workbook tempWorkbook = new Workbook();
                tempWorkbook.Save(inputPath, SaveFormat.Xlsm);
                tempWorkbook.Dispose();

                Console.WriteLine($"Created \"{inputPath}\".");
            }

            // Load the workbook.
            Workbook workbook = null;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Access the VBA project. The property may return null if the workbook has no VBA project.
            VbaProject vbaProject = workbook.VbaProject;
            if (vbaProject == null)
            {
                Console.WriteLine("The workbook does not contain a VBA project.");
                // To create a VBA project we must save the workbook as a macro‑enabled file and reload it.
                string tempPath = Path.GetTempFileName();
                try
                {
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook.Dispose();
                    workbook = new Workbook(tempPath);
                    vbaProject = workbook.VbaProject;
                    File.Delete(tempPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Unable to create a VBA project: {ex.Message}");
                    return;
                }

                if (vbaProject == null)
                {
                    Console.WriteLine("Failed to initialize a VBA project.");
                    return;
                }

                Console.WriteLine("A new VBA project has been created.");
            }

            // Check the protection status using the IsProtected property.
            bool isProtected = vbaProject.IsProtected;
            Console.WriteLine($"VBA Project protection status: {(isProtected ? "Protected" : "Not protected")}");

            if (isProtected)
            {
                Console.WriteLine("The VBA project is protected. No further modifications will be performed.");
                workbook.Dispose();
                return;
            }

            // Since the project is not protected, we can safely modify it.
            try
            {
                // Example operation: add a new standard module with a simple macro.
                int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "DemoModule");
                VbaModule module = vbaProject.Modules[moduleIndex];
                module.Codes = "Sub HelloWorld()\r\n    MsgBox \"Hello from Aspose.Cells!\"\r\nEnd Sub";

                // Save the modified workbook.
                string outputPath = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                    "VbaProjectModified.xlsm");

                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while modifying VBA project: {ex.Message}");
            }
            finally
            {
                workbook.Dispose();
            }
        }
    }
}
