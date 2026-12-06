// Title: Load a macro‑enabled XLSM workbook from a MemoryStream and verify VBA modules using Aspose.Cells for .NET
// Common Searches: how to read an xlsm file from a MemoryStream with Aspose.Cells in C# | detect if an Excel workbook contains VBA macros using Aspose.Cells | list VBA modules in a macro‑enabled workbook with Aspose.Cells .NET | verify Workbook.HasMacro before accessing VbaProject in C# | load Excel file bytes into Aspose.Cells Workbook
// Tags: load xlsm workbook from memory stream Aspose.Cells | check Workbook.HasMacro property | access VbaProject modules Aspose.Cells | enumerate VBA module names C# | handle macro‑enabled Excel files Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The example reads a macro‑enabled .xlsm file into a byte array, wraps it in a MemoryStream, creates an Aspose.Cells Workbook from the stream, verifies the HasMacro flag, accesses the VbaProject, counts and lists each VBA module's name and type, and includes error handling for missing macros or a null VBA project.
class Program
{
    static void Main()
    {
        // Path to a macro‑enabled workbook (xlsm). Adjust as needed.
        const string inputPath = "sample.xlsm";

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: File not found – {inputPath}");
            return;
        }

        try
        {
            // Load the file into a byte array and then into a MemoryStream.
            byte[] fileBytes = File.ReadAllBytes(inputPath);
            using (MemoryStream ms = new MemoryStream(fileBytes))
            {
                // Initialize the Workbook from the memory stream.
                Workbook workbook = new Workbook(ms);

                // Verify that the workbook reports having macros.
                if (!workbook.HasMacro)
                {
                    Console.WriteLine("The workbook does not contain any macros.");
                    return;
                }

                // Access the VBA project and its modules.
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook reports macros but the VBA project is null.");
                    return;
                }

                // Count the modules.
                int moduleCount = vbaProject.Modules.Count;
                if (moduleCount == 0)
                {
                    Console.WriteLine("The VBA project exists but contains no modules.");
                }
                else
                {
                    Console.WriteLine($"The workbook contains {moduleCount} VBA module(s).");
                    // Optionally list module names.
                    for (int i = 0; i < moduleCount; i++)
                    {
                        VbaModule module = vbaProject.Modules[i];
                        Console.WriteLine($"  Module {i + 1}: Name = {module.Name}, Type = {module.Type}");
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}
