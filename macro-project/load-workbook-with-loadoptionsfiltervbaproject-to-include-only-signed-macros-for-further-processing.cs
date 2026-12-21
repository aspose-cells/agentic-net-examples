// Title: Load an XLSM workbook and work with only signed VBA macros using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# load XLSM workbook and retrieve only signed VBA macros | How to check if VBA project is signed with Aspose.Cells .NET | List modules of a signed VBA project in an Excel file using Aspose.Cells | Count lines of code in signed VBA modules with Aspose.Cells C# | Filter VBA project by signature when loading workbook with Aspose.Cells
// Tags: load signed VBA macros Aspose.Cells .NET | enumerate VBA modules Aspose.Cells C# | check VBA project signature Aspose.Cells | count lines of code in VBA modules C# | process signed VBA project Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace LoadSignedVbaMacros
{
    // The example validates the input path, loads the specified XLSM workbook with Aspose.Cells, accesses its VbaProject, verifies that the project is signed and the signature is valid, enumerates each signed VBA module displaying its name, type, and a code snippet, and finally computes the total number of code lines across all signed modules while handling any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: LoadSignedVbaMacros <path-to-xlsm-file>");
                return;
            }

            string workbookPath = args[0];

            // Ensure the file exists before attempting to load it
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook (no specific filter for signed VBA in this version)
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project (if any)
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("No VBA project found in the workbook.");
                    return;
                }

                Console.WriteLine($"VBA Project Name: {vbaProject.Name}");
                Console.WriteLine($"Is Signed: {vbaProject.IsSigned}");
                Console.WriteLine($"Is Signature Valid: {vbaProject.IsValidSigned}");

                if (!vbaProject.IsSigned)
                {
                    Console.WriteLine("The loaded VBA project is not signed. No signed macros are available.");
                    return;
                }

                // List all VBA modules contained in the signed project
                Console.WriteLine("\nSigned VBA Modules:");
                for (int i = 0; i < vbaProject.Modules.Count; i++)
                {
                    VbaModule module = vbaProject.Modules[i];
                    Console.WriteLine($"- Module Index: {i}");
                    Console.WriteLine($"  Name       : {module.Name}");
                    Console.WriteLine($"  Type       : {module.Type}");
                    Console.WriteLine($"  Code (first 200 chars):");

                    string codes = module.Codes ?? string.Empty;
                    string codeSnippet = codes.Length > 200 ? codes.Substring(0, 200) + "..." : codes;
                    Console.WriteLine(codeSnippet);
                    Console.WriteLine();
                }

                // Example further processing: count total lines of code across all signed modules
                int totalLines = 0;
                foreach (VbaModule module in vbaProject.Modules)
                {
                    if (!string.IsNullOrEmpty(module.Codes))
                    {
                        totalLines += module.Codes.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None).Length;
                    }
                }
                Console.WriteLine($"Total lines of code in signed VBA project: {totalLines}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while loading the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
