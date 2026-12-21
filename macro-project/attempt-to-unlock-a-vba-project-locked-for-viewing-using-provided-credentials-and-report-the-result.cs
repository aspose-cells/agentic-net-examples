// Title: How to unlock a VBA project locked for viewing in a macro‑enabled Excel (.xlsm) file using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells unlock VBA project locked for view in .xlsm | remove VBA view protection from macro-enabled workbook using Aspose.Cells | Aspose.Cells VbaProject.Protect false password to unlock VBA project | programmatically unlock VBA project in Excel file with Aspose.Cells .NET | unlock VBA project without password using Aspose.Cells C#
// Tags: unlock VBA project using Aspose.Cells C# | remove view lock from .xlsm with VbaProject.Protect | Aspose.Cells VBA project protection removal | programmatic VBA view protection disable in .NET | VbaProject.Protect method unlock example

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The example loads a macro‑enabled Excel workbook, checks if it contains a VBA project and whether it is locked for viewing, then calls VbaProject.Protect(false, password) (or null) to remove the view lock, saves the workbook as a new *_unlocked.xlsm file, reloads it to verify the unlock, and reports the result.
class Program
{
    static void Main(string[] args)
    {
        if (args.Length == 0)
        {
            Console.WriteLine("Please provide the path to a macro-enabled Excel file (e.g., *.xlsm).");
            return;
        }

        string filePath = args[0];
        string password = args.Length > 1 ? args[1] : null;

        if (!File.Exists(filePath))
        {
            Console.WriteLine($"File not found: {filePath}");
            return;
        }

        try
        {
            // Load the workbook (auto-detect format)
            Workbook workbook = new Workbook(filePath);

            // Ensure the workbook actually contains a VBA project
            VbaProject vbaProject = workbook.VbaProject;
            if (vbaProject == null)
            {
                Console.WriteLine("The workbook does not contain a VBA project.");
                return;
            }

            Console.WriteLine($"Initial VBA lock state: IsLockedForView = {vbaProject.IsLockedForView}");

            // If the project is not locked, nothing to do
            if (!vbaProject.IsLockedForView)
            {
                Console.WriteLine("VBA project is already unlocked for viewing.");
                return;
            }

            // Attempt to unlock
            // According to Aspose.Cells API, calling Protect with islockedForViewing = false
            // and a correct password (or null/empty to remove protection) will unlock it.
            // If a password is required, supply it; otherwise pass null.
            try
            {
                if (!string.IsNullOrEmpty(password))
                {
                    // Provide the password and indicate we do NOT want to lock for viewing
                    vbaProject.Protect(false, password);
                }
                else
                {
                    // No password supplied – attempt to remove protection
                    vbaProject.Protect(false, null);
                }

                // Save to a temporary file to persist changes
                string tempPath = Path.Combine(Path.GetDirectoryName(filePath),
                                               Path.GetFileNameWithoutExtension(filePath) + "_unlocked.xlsm");
                workbook.Save(tempPath, SaveFormat.Xlsm);

                // Reload to verify the state
                Workbook verifyWb = new Workbook(tempPath);
                bool unlocked = !verifyWb.VbaProject.IsLockedForView;

                Console.WriteLine(unlocked
                    ? $"Success: VBA project unlocked. Saved as {tempPath}"
                    : "Failed: VBA project is still locked after attempted unlock.");
            }
            catch (Exception unlockEx)
            {
                Console.WriteLine($"Error while attempting to unlock VBA project: {unlockEx.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error processing workbook: {ex.Message}");
        }
    }
}
