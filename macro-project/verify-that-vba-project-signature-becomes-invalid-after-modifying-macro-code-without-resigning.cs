// Title: C# Aspose.Cells example: Verify that editing a signed VBA module invalidates the VBA project signature in an XLSM workbook
// Common Searches: how to use Aspose.Cells in C# to check VBA project signature after modifying macro code | detect invalid VBA signature in a signed XLSM file when code is changed with Aspose.Cells | C# check IsValidSigned property of a VBA project after appending comment to a module | Aspose.Cells VbaProject signature validation example for macro-enabled workbooks | verify that a signed VBA project remains signed but becomes invalid after edit using .NET
// Tags: Aspose.Cells VbaProject IsValidSigned verification | C# modify VBA module without re-signing | XLSM workbook VBA signature validation | detect changed VBA code signature using Aspose.Cells | check VBA project signed status after edit | Aspose.Cells macro project signature integrity

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaSignatureValidationDemo
{
    // The sample loads an XLSM workbook containing a signed VBA project, displays its IsSigned and IsValidSigned flags, appends a comment to the first VBA module without re‑signing, saves the workbook, reloads it, and then confirms that IsSigned stays true while IsValidSigned becomes false, demonstrating that the signature is invalidated after code modification.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the original workbook that already contains a signed VBA project.
            // Ensure this file exists in the same folder as the executable or provide a full path.
            string signedWorkbookPath = "SignedVbaWorkbook.xlsm";

            if (!File.Exists(signedWorkbookPath))
            {
                Console.WriteLine($"Error: The signed workbook \"{signedWorkbookPath}\" was not found.");
                Console.WriteLine("Place a macro‑enabled workbook with a signed VBA project at the specified location and rerun the program.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // Step 1: Load the signed workbook and display initial signature status.
                // ------------------------------------------------------------
                Workbook signedWorkbook = new Workbook(signedWorkbookPath);
                VbaProject vbaProject = signedWorkbook.VbaProject;

                Console.WriteLine("=== Initial Signature Status ===");
                Console.WriteLine($"IsSigned      : {vbaProject.IsSigned}");
                Console.WriteLine($"IsValidSigned : {vbaProject.IsValidSigned}");
                Console.WriteLine();

                // ------------------------------------------------------------
                // Step 2: Modify the VBA code without re‑signing.
                // ------------------------------------------------------------
                if (vbaProject.Modules.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any VBA modules to modify.");
                    return;
                }

                // Get the first module (you can choose any module you like)
                VbaModule module = vbaProject.Modules[0];
                Console.WriteLine($"Modifying module \"{module.Name}\"...");

                // Append a harmless comment line to the existing code.
                string originalCode = module.Codes ?? string.Empty;
                string modifiedCode = originalCode + "\r\n' Added comment to invalidate signature";
                module.Codes = modifiedCode;

                // ------------------------------------------------------------
                // Step 3: Save the modified workbook.
                // ------------------------------------------------------------
                string modifiedWorkbookPath = "ModifiedVbaWorkbook.xlsm";
                signedWorkbook.Save(modifiedWorkbookPath, SaveFormat.Xlsm);
                Console.WriteLine($"Modified workbook saved as \"{modifiedWorkbookPath}\".");
                Console.WriteLine();

                // ------------------------------------------------------------
                // Step 4: Reload the modified workbook and check signature again.
                // ------------------------------------------------------------
                Workbook reloadedWorkbook = new Workbook(modifiedWorkbookPath);
                VbaProject reloadedVbaProject = reloadedWorkbook.VbaProject;

                Console.WriteLine("=== Post‑Modification Signature Status ===");
                Console.WriteLine($"IsSigned      : {reloadedVbaProject.IsSigned}");
                Console.WriteLine($"IsValidSigned : {reloadedVbaProject.IsValidSigned}");
                Console.WriteLine();

                // ------------------------------------------------------------
                // Expected outcome:
                //   - IsSigned remains true because the signature blob is still present.
                //   - IsValidSigned becomes false because the VBA code was altered.
                // ------------------------------------------------------------
                if (reloadedVbaProject.IsSigned && !reloadedVbaProject.IsValidSigned)
                {
                    Console.WriteLine("Result: The VBA project signature is now invalid as expected after code modification.");
                }
                else if (!reloadedVbaProject.IsSigned)
                {
                    Console.WriteLine("Result: The VBA project is no longer marked as signed (unexpected for this test).");
                }
                else
                {
                    Console.WriteLine("Result: The signature is still reported as valid (unexpected – the modification may not have been detected).");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
