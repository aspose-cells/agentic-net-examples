// Title: Protect a VBA project in a macro-enabled workbook loaded from a UNC network share using Aspose.Cells for .NET
// Common Searches: how to protect a VBA project in an .xlsm file with Aspose.Cells for .NET | load a workbook from a UNC network share and apply VBA protection using C# | validate VBA project password after saving a macro-enabled workbook with Aspose.Cells | protect VBA project without locking for viewing in Aspose.Cells C# example | save macro-enabled workbook after VBA project protection using Aspose.Cells
// Tags: Aspose.Cells VBA project protection | UNC network share workbook loading C# | save macro-enabled .xlsm with VBA protection | VbaProject.ValidatePassword example | protect VBA project without view lock Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// Demonstrates loading a macro‑enabled .xlsm workbook from a UNC network share, protecting its VBA project with a password (without the locked‑for‑view option), saving the file, and reloading it to confirm that the VBA project remains protected and the password validates, using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        // Path to the workbook on a network share (must be a macro‑enabled file, e.g., .xlsm)
        string networkPath = @"\\Server\Share\Sample.xlsm";

        // Path where the protected workbook will be saved (temporary location in this example)
        string outputPath = Path.Combine(Path.GetTempPath(), "Sample_Protected.xlsm");

        // Password used to protect the VBA project
        string password = "MySecret";

        try
        {
            // Load the workbook from the network share
            Workbook workbook = new Workbook(networkPath);
            Console.WriteLine($"Loaded workbook from \"{networkPath}\".");

            // Access the VBA project; it must exist in the source file
            VbaProject vbaProject = workbook.VbaProject;
            if (vbaProject == null)
            {
                Console.WriteLine("The workbook does not contain a VBA project. Cannot apply protection.");
                return;
            }

            // Protect the VBA project.
            // The first argument (isLockedForViewing) is set to false because we only want password protection,
            // not the "locked for view" state.
            vbaProject.Protect(false, password);
            Console.WriteLine("VBA project has been protected with a password.");

            // Save the workbook as a macro‑enabled file
            workbook.Save(outputPath, SaveFormat.Xlsm);
            Console.WriteLine($"Protected workbook saved to \"{outputPath}\".");

            // Reload the saved workbook to verify that protection persisted
            Workbook reloadedWorkbook = new Workbook(outputPath);
            VbaProject reloadedVba = reloadedWorkbook.VbaProject;

            if (reloadedVba == null)
            {
                Console.WriteLine("Reloaded workbook does not contain a VBA project.");
            }
            else
            {
                Console.WriteLine($"VBA project IsProtected after reload: {reloadedVba.IsProtected}");

                // Validate the password to ensure it matches the one used for protection
                bool isPasswordValid = reloadedVba.ValidatePassword(password);
                Console.WriteLine($"Password validation result: {isPasswordValid}");
            }
        }
        catch (Exception ex)
        {
            // Report any unexpected errors; do not hide failures
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
