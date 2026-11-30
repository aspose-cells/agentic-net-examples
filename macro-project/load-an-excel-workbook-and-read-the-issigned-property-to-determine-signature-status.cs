// Title: C# – Load an Excel workbook with Aspose.Cells and check whether its VBA project is signed
// Common Searches: how to use Aspose.Cells in C# to find out if an Excel file's VBA project is signed | C# code to read the IsSigned flag of a VBA project in an .xlsx using Aspose.Cells | determine if a macro-enabled workbook contains a signed VBA project with Aspose.Cells .NET | Aspose.Cells VbaProject IsSigned property example for .NET developers | check validity of VBA macro signature in Excel using Aspose.Cells C# API
// Tags: Aspose.Cells VBA project signature detection | C# read VbaProject IsSigned property | detect signed macros in Excel workbook .NET | validate VBA macro signature with Aspose.Cells | load workbook and inspect VBA project signing status

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;   // Required for VbaProject

// The example loads an Excel file using Aspose.Cells, accesses its VbaProject, reads the IsSigned flag, reports whether the VBA project is signed, and if signed, shows the IsValidSigned status, while handling missing files and runtime exceptions.
class Program
{
    static void Main(string[] args)
    {
        // Expect the path to the Excel file as the first argument.
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <excel-file-path>");
            return;
        }

        string filePath = args[0];

        // Verify that the file exists before attempting to load it.
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: File not found – \"{filePath}\"");
            return;
        }

        try
        {
            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(filePath);

            // Access the VBA project (may be null if the workbook has no macros).
            VbaProject vbaProject = workbook.VbaProject;

            if (vbaProject == null)
            {
                Console.WriteLine("The workbook does not contain a VBA project.");
                return;
            }

            // Determine whether the VBA project is signed.
            bool isSigned = vbaProject.IsSigned;
            Console.WriteLine($"VBA project signed: {isSigned}");

            // If signed, also report whether the signature is valid.
            if (isSigned)
            {
                Console.WriteLine($"Signature valid: {vbaProject.IsValidSigned}");
            }
        }
        catch (Exception ex)
        {
            // Report any errors that occur while loading or processing the workbook.
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
