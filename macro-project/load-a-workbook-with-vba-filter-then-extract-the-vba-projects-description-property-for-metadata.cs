// Title: Extract VBA project name and metadata from an XLSM workbook using Aspose.Cells for .NET
// Common Searches: how to get VBA project name from an xlsm file with Aspose.Cells in C# | retrieve VBA project signed status and protection flags using Aspose.Cells .NET | list all VBA modules in a macro‑enabled workbook with Aspose.Cells | read VBA project description property from a workbook using Aspose.Cells API | load VBA project from xlsm and display module count with Aspose.Cells for C#
// Tags: vba project name extraction Aspose.Cells | vba project signed status check Aspose.Cells | enumerate vba modules Aspose.Cells | load xlsm workbook with VBA Aspose.Cells | vba project metadata retrieval .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaMetadata
{
    // The example loads a macro‑enabled XLSM workbook with Aspose.Cells, accesses its VbaProject, extracts the project name as a description, and reads additional metadata such as signed status, protection flags, and module count, then prints the information and optionally lists each module's name and type.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path.
            string workbookPath = args.Length > 0 ? args[0] : "SampleWithVba.xlsm";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook. Aspose.Cells automatically loads the VBA project
                // for macro‑enabled files (xlsm, xlsb, etc.).
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project.
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Extract the description metadata.
                // Aspose.Cells does not expose a dedicated "Description" property,
                // but the VBA project name is commonly used as its description.
                string description = vbaProject.Name ?? "(no name)";

                // Additional useful metadata (optional).
                bool isSigned = vbaProject.IsSigned;
                bool isLockedForView = vbaProject.IsLockedForView;
                bool isProtected = vbaProject.IsProtected;
                int moduleCount = vbaProject.Modules.Count;

                // Output the extracted information.
                Console.WriteLine("=== VBA Project Metadata ===");
                Console.WriteLine($"File: {Path.GetFileName(workbookPath)}");
                Console.WriteLine($"Description (Project Name): {description}");
                Console.WriteLine($"Is Signed: {isSigned}");
                Console.WriteLine($"Is Valid Signed: {vbaProject.IsValidSigned}");
                Console.WriteLine($"Is Locked For View: {isLockedForView}");
                Console.WriteLine($"Is Protected: {isProtected}");
                Console.WriteLine($"Number of Modules: {moduleCount}");

                // List module names (optional, helps verify the project was loaded).
                if (moduleCount > 0)
                {
                    Console.WriteLine("Modules:");
                    for (int i = 0; i < moduleCount; i++)
                    {
                        VbaModule module = vbaProject.Modules[i];
                        Console.WriteLine($"  - {module.Name} (Type: {module.Type})");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
