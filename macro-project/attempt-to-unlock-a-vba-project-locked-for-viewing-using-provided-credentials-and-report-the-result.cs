// Title: How to unlock a VBA project locked for view in an .xlsm workbook using Aspose.Cells for .NET (C#)
// Common Searches: asp.net c# unlock VBA project locked for view in macro-enabled workbook with Aspose.Cells | remove VBA view lock from .xlsm file programmatically using Aspose.Cells | validate VBA project password and unlock it using Aspose.Cells VbaProject API | how to use VbaProject.Protect to disable view protection in C# | save unlocked macro-enabled workbook after removing VBA password with Aspose.Cells
// Tags: Aspose.Cells VbaProject view lock removal | C# validate VBA password Aspose.Cells | VbaProject.Protect to disable view protection | save macro-enabled workbook after unlocking VBA | IsLockedForView property usage

using System;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The example loads a macro‑enabled .xlsm workbook, checks the IsLockedForView flag of its VbaProject, validates a supplied password with ValidatePassword, removes the view lock by calling VbaProject.Protect(false, null), and saves the workbook with the VBA project unlocked.
class Program
{
    static void Main(string[] args)
    {
        // Path to the macro‑enabled workbook that contains a locked VBA project.
        // Adjust the path as needed for your environment.
        string inputPath = "LockedVbaProject.xlsm";

        // Password that should unlock the VBA project.
        // In a real scenario this could be supplied via command line, config, etc.
        string password = "password123";

        // Output path after attempting to unlock.
        string outputPath = "UnlockedVbaProject.xlsm";

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // Access the VBA project.
            VbaProject vbaProject = workbook.VbaProject;

            // Report initial lock state.
            Console.WriteLine($"Is VBA project locked for view? {vbaProject.IsLockedForView}");

            // If it is not locked, nothing more to do.
            if (!vbaProject.IsLockedForView)
            {
                Console.WriteLine("VBA project is already unlocked.");
                workbook.Save(outputPath, SaveFormat.Xlsm);
                return;
            }

            // Validate the supplied password.
            bool passwordValid = vbaProject.ValidatePassword(password);
            Console.WriteLine($"Password validation result: {passwordValid}");

            if (!passwordValid)
            {
                Console.WriteLine("Provided password is incorrect. Cannot unlock the VBA project.");
                return;
            }

            // Unlock the project. According to the API, calling Protect with
            // islockedForViewing = false and password = null removes the lock.
            vbaProject.Protect(false, null);
            Console.WriteLine("VBA project unlocked successfully.");

            // Verify that the lock has been removed.
            Console.WriteLine($"Is VBA project still locked for view? {vbaProject.IsLockedForView}");

            // Save the workbook with the unlocked VBA project.
            workbook.Save(outputPath, SaveFormat.Xlsm);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
