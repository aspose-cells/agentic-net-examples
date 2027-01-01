// Title: Load an XLSM workbook and list all VBA macro names using Aspose.Cells for .NET
// Common Searches: how to read VBA macro names from an .xlsm file with Aspose.Cells in C# | enumerate procedures in a VBA project of a macro‑enabled workbook using Aspose.Cells .NET | list all Sub and Function names from a loaded workbook's VbaProject with Aspose.Cells | C# Aspose.Cells example to get macro names from a macro‑enabled Excel file | retrieve VBA module procedure names after loading an XLSM workbook with Aspose.Cells
// Tags: load macro‑enabled workbook Aspose.Cells | enumerate VBA procedures Aspose.Cells | iterate VbaProject modules C# | extract macro names from VBA code | parse Sub and Function declarations C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The sample creates a temporary XLSM workbook, adds a VBA project with a standard module containing a Sub and a Function, saves it, then loads the workbook with Aspose.Cells, accesses the VbaProject, iterates through each VbaModule, parses the module code to find lines starting with Sub or Function, extracts the procedure names, prints the macro names, and finally cleans up the temporary file.
class Program
{
    static void Main()
    {
        // Path for the temporary macro‑enabled workbook
        string tempFile = Path.Combine(Path.GetTempPath(), "TempMacroWorkbook.xlsm");

        try
        {
            // ---------------------------------------------------------------
            // Step 1: Create a workbook and add a VBA project with macros
            // ---------------------------------------------------------------
            Workbook wbCreate = new Workbook();

            // Initialize VBA project
            VbaProject vbaProject = wbCreate.VbaProject;
            vbaProject.Name = "DemoVbaProject";

            // Add a standard module (using Class type which is supported)
            int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "DemoModule");
            VbaModule demoModule = vbaProject.Modules[moduleIndex];
            demoModule.Codes =
@"Sub HelloWorld()
    MsgBox ""Hello, World!""
End Sub

Function AddNumbers(a As Long, b As Long) As Long
    AddNumbers = a + b
End Function";

            // Save as macro‑enabled workbook
            wbCreate.Save(tempFile, SaveFormat.Xlsm);
            Console.WriteLine($"Created temporary workbook with VBA at: {tempFile}");

            // ---------------------------------------------------------------
            // Step 2: Load the workbook (full load; VBA project will be available)
            // ---------------------------------------------------------------
            if (!File.Exists(tempFile))
            {
                Console.WriteLine("Temporary workbook was not found.");
                return;
            }

            Workbook wbLoad = new Workbook(tempFile);
            VbaProject loadedVbaProject = wbLoad.VbaProject;

            if (loadedVbaProject == null)
            {
                Console.WriteLine("No VBA project was loaded.");
                Cleanup(tempFile);
                return;
            }

            Console.WriteLine($"\nLoaded VBA Project Name: {loadedVbaProject.Name}");
            Console.WriteLine("Enumerating macro names (procedures) in each module:");

            // ---------------------------------------------------------------
            // Step 3: Enumerate macro (procedure) names from each module
            // ---------------------------------------------------------------
            foreach (VbaModule module in loadedVbaProject.Modules)
            {
                Console.WriteLine($"\nModule: {module.Name} (Type: {module.Type})");

                if (string.IsNullOrEmpty(module.Codes))
                {
                    Console.WriteLine("  (No code in this module)");
                    continue;
                }

                // Simple parsing: look for lines that start with Sub or Function
                string[] lines = module.Codes.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
                foreach (string rawLine in lines)
                {
                    string line = rawLine.Trim();

                    if (line.StartsWith("Sub ", StringComparison.OrdinalIgnoreCase) ||
                        line.StartsWith("Function ", StringComparison.OrdinalIgnoreCase))
                    {
                        // Extract the procedure name (text between the first space and the first '(' )
                        int nameStart = line.IndexOf(' ') + 1;
                        int nameEnd = line.IndexOf('(');
                        string procName = nameEnd > nameStart
                            ? line.Substring(nameStart, nameEnd - nameStart).Trim()
                            : line.Substring(nameStart).Trim();

                        Console.WriteLine($"  Macro: {procName}");
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
        finally
        {
            // Clean up the temporary file
            Cleanup(tempFile);
        }
    }

    private static void Cleanup(string filePath)
    {
        try
        {
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
                Console.WriteLine($"\nTemporary file deleted: {filePath}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to delete temporary file: {ex.Message}");
        }
    }
}
