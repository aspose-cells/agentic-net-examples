// Title: C# example: Detect and log a warning when an Aspose.Cells VBA project is locked for viewing
// Common Searches: how to check if a VBA project is locked for viewing with Aspose.Cells in C# | Aspose.Cells detect locked VBA project and output warning | C# code to read VbaProject.IsLockedForView property in an .xlsm workbook | log warning when macro project protection is enabled using Aspose.Cells | validate VBA project password and unlock with Aspose.Cells .NET
// Tags: Aspose.Cells VbaProject lock detection | C# check VBA project protection status | log warning for locked macro project | unprotect VBA project with password Aspose.Cells | macro-enabled workbook lock status .xlsm

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaProjectLockCheck
{
    // The sample loads (or creates) a macro‑enabled workbook, accesses its VbaProject, reads the IsProtected and IsLockedForView properties, writes the protection details to the console, logs a warning when the project is locked for viewing, validates the password, and demonstrates how to unprotect the VBA project using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                Workbook workbook;
                string workbookPath;

                // Determine source workbook
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    workbookPath = args[0];
                    Console.WriteLine($"Loading workbook from \"{workbookPath}\"...");
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    // No valid input file supplied – create a demo workbook with a locked VBA project
                    Console.WriteLine("No input file supplied or file not found. Creating a demo workbook with a locked VBA project.");

                    workbook = new Workbook();

                    // Ensure the workbook is macro‑enabled by saving as .xlsm later
                    VbaProject vbaProject = workbook.VbaProject;

                    // Add a simple module so the VBA project actually exists
                    int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Procedural, "DemoModule");
                    VbaModule module = vbaProject.Modules[moduleIndex];
                    module.Codes = "Sub DemoMacro()\r\n    MsgBox \"Demo\"\r\nEnd Sub";

                    // Protect the VBA project and lock it for viewing
                    vbaProject.Protect(islockedForViewing: true, password: "demoPassword");

                    // Save the demo workbook so we can reload it (optional, demonstrates persistence)
                    string demoPath = Path.Combine(Path.GetTempPath(), "DemoLockedVbaProject.xlsm");
                    workbook.Save(demoPath, SaveFormat.Xlsm);
                    Console.WriteLine($"Demo workbook saved to \"{demoPath}\".");

                    // Reload the saved workbook to work with a persisted file
                    workbookPath = demoPath;
                    workbook = new Workbook(workbookPath);
                }

                // Access the VBA project
                VbaProject project = workbook.VbaProject;

                if (project == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Check protection status
                bool isProtected = project.IsProtected;
                bool isLockedForView = project.IsLockedForView; // Preferred property (non‑obsolete)

                Console.WriteLine($"VBA Project Protection Status:");
                Console.WriteLine($"  IsProtected      : {isProtected}");
                Console.WriteLine($"  IsLockedForView  : {isLockedForView}");

                // Log warning if locked for viewing
                if (isLockedForView)
                {
                    Console.WriteLine("WARNING: The VBA project is locked for viewing. Its source code cannot be displayed.");
                }
                else
                {
                    Console.WriteLine("The VBA project is not locked for viewing.");
                }

                // Optional: demonstrate unlocking (for completeness)
                if (isProtected && isLockedForView)
                {
                    Console.WriteLine("Attempting to unprotect the VBA project using the known password...");

                    // Validate password first (optional but demonstrates API usage)
                    bool passwordValid = project.ValidatePassword("demoPassword");
                    Console.WriteLine($"Password validation result: {passwordValid}");

                    if (passwordValid)
                    {
                        // Unprotect by calling Protect with empty password and false lock flag
                        project.Protect(islockedForViewing: false, password: string.Empty);
                        Console.WriteLine("VBA project has been unprotected.");
                    }
                    else
                    {
                        Console.WriteLine("Unable to unprotect: password validation failed.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"ERROR: An exception occurred - {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
