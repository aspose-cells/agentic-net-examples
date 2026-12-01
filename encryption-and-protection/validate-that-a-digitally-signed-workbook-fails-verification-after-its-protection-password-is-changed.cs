// Title: How to confirm that changing a VBA project's protection password invalidates its digital signature in an XLSM workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# verify VBA project signature becomes invalid after protecting with a new password | Check digital signature status of a signed XLSM file after changing VBA project password using Aspose.Cells | C# code to load a signed workbook, change VBA project password, and test IsValidSigned property | Aspose.Cells example for detecting a broken VBA digital signature after modifying protection password | How to detect an invalid VBA digital signature after workbook password change in .NET
// Tags: VbaProject.Protect invalidates signature | Aspose.Cells VBA digital signature check | IsValidSigned property after password change | Signed XLSM workbook modification C# | Load modify save signed workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace DigitalSignatureVerification
{
    // The example loads a signed XLSM workbook, displays the initial VBA project signature status, changes the VBA project protection password with VbaProject.Protect, saves the workbook, reloads it, and then uses IsSigned and IsValidSigned to verify that the digital signature is no longer valid after the password change.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input signed workbook and the output workbook after password change
            const string inputPath = "SignedWorkbook.xlsm";
            const string outputPath = "SignedWorkbook_Modified.xlsm";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // Step 1: Load the signed workbook (contains a signed VBA project)
                // ------------------------------------------------------------
                Workbook signedWorkbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // Step 2: Check initial signature status
                // ------------------------------------------------------------
                Console.WriteLine("=== Initial Signature Status ===");
                Console.WriteLine($"VBA Project IsSigned      : {signedWorkbook.VbaProject.IsSigned}");
                Console.WriteLine($"VBA Project IsValidSigned : {signedWorkbook.VbaProject.IsValidSigned}");

                if (!signedWorkbook.VbaProject.IsSigned)
                {
                    Console.WriteLine("The workbook does not contain a signed VBA project. Exiting.");
                    return;
                }

                // ------------------------------------------------------------
                // Step 3: Change the VBA project protection password
                // ------------------------------------------------------------
                // The Protect method takes two parameters:
                //   bool isLockedForViewing – true to lock the project for viewing
                //   string password          – the new protection password (null to unprotect)
                // Changing the password after the project has been signed should invalidate the signature.
                const string newPassword = "NewSecret123";
                signedWorkbook.VbaProject.Protect(true, newPassword);
                Console.WriteLine($"VBA project protection password changed to \"{newPassword}\".");

                // ------------------------------------------------------------
                // Step 4: Save the modified workbook
                // ------------------------------------------------------------
                signedWorkbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");

                // ------------------------------------------------------------
                // Step 5: Reload the modified workbook and verify signature again
                // ------------------------------------------------------------
                Workbook reloadedWorkbook = new Workbook(outputPath);

                Console.WriteLine("\n=== Post‑Modification Signature Status ===");
                Console.WriteLine($"VBA Project IsSigned      : {reloadedWorkbook.VbaProject.IsSigned}");
                Console.WriteLine($"VBA Project IsValidSigned : {reloadedWorkbook.VbaProject.IsValidSigned}");

                // According to the task, the signature should now be invalid.
                if (reloadedWorkbook.VbaProject.IsSigned && !reloadedWorkbook.VbaProject.IsValidSigned)
                {
                    Console.WriteLine("Result: Signature verification failed as expected after password change.");
                }
                else if (!reloadedWorkbook.VbaProject.IsSigned)
                {
                    Console.WriteLine("Result: VBA project is no longer recognized as signed after password change.");
                }
                else
                {
                    Console.WriteLine("Result: Unexpected – signature is still valid after password change.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
