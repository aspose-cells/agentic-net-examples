// Title: Validate a VBA project's digital signature in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells check if VBA project in Excel file is digitally signed | How to use Workbook.VbaProject.IsValidSigned to verify macro signature in .NET | Validate VBA macro digital signature in an .xlsx using Aspose.Cells C# example | Determine if Excel workbook contains a signed VBA project with Aspose.Cells | Aspose.Cells .NET code to read VBA project signature status
// Tags: Aspose.Cells VBA signature validation | Workbook.VbaProject.IsValidSigned API | C# detect signed macro in Excel | preserve VBA project when loading workbook | check VBA project IsSigned property Aspose

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace VbaSignatureValidator
{
    // The C# console app loads an Excel workbook while preserving its VBA project, accesses the VbaProject object, and uses the IsSigned and IsValidSigned properties to report whether the macro project is signed and whether the signature is valid. It includes argument validation, file existence checks, and exception handling for robust execution.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Validate input arguments
            // -----------------------------------------------------------------
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: VbaSignatureValidator <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 2. Load the workbook (preserves VBA)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(workbookPath);

                // -----------------------------------------------------------------
                // 3. Access the VBA project
                // -----------------------------------------------------------------
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The loaded workbook does not contain a VBA project.");
                    return;
                }

                // -----------------------------------------------------------------
                // 4. Validate the VBA project's digital signature
                // -----------------------------------------------------------------
                // Aspose.Cells provides the IsValidSigned property for this purpose.
                bool isSignatureValid = vbaProject.IsValidSigned;

                // -----------------------------------------------------------------
                // 5. Output the result
                // -----------------------------------------------------------------
                Console.WriteLine($"Workbook: {Path.GetFileName(workbookPath)}");
                Console.WriteLine($"VBA Project Signed   : {vbaProject.IsSigned}");
                Console.WriteLine($"Signature Validation : {isSignatureValid}");
            }
            catch (Exception ex)
            {
                // -----------------------------------------------------------------
                // 6. General error handling
                // -----------------------------------------------------------------
                Console.WriteLine("An unexpected error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
