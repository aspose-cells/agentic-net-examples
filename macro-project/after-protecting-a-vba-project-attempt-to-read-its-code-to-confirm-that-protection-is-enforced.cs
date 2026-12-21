// Title: Protect a VBA project for view in an XLSM workbook and confirm code invisibility with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells protect VBA project lock for view and check IsLockedForView | read VBA module code after protecting workbook with Aspose.Cells .NET | unprotect VBA project programmatically using password in Aspose.Cells | determine VBA project protection status in a macro-enabled XLSM file with Aspose.Cells | verify that VBA code is hidden after applying lock‑for‑view in Aspose.Cells
// Tags: protect VBA project for view using Aspose.Cells | inspect VBA project IsLockedForView flag in C# | retrieve VBA module code after protection with Aspose.Cells | remove VBA project lock with password via Aspose.Cells | handle VBA security in macro-enabled XLSM workbook

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The example creates a macro‑enabled XLSM workbook, adds a VBA class module, and saves it. It then protects the VBA project with a password and the lock‑for‑view option using wb.VbaProject.Protect(true, password). After saving, the workbook is reloaded, the IsProtected and IsLockedForView properties are displayed, and an attempt to read the module's Codes property demonstrates that the code is hidden (empty or exception). The code then unprotects the project with the same password (Protect(false, password)), saves again, reloads, and confirms that the VBA code becomes visible.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook and add a VBA module with some simple code.
            // -----------------------------------------------------------------
            string tempPath = Path.Combine(Environment.CurrentDirectory, "temp.xlsm");
            string protectedPath = Path.Combine(Environment.CurrentDirectory, "protected.xlsm");

            // Create a new workbook (empty) and save as macro‑enabled to instantiate VbaProject
            Workbook wb = new Workbook();
            wb.Save(tempPath, SaveFormat.Xlsm);

            // Reload the workbook so the VbaProject is available
            if (!File.Exists(tempPath))
                throw new FileNotFoundException("Failed to create temporary workbook.", tempPath);
            wb = new Workbook(tempPath);

            // Add a VBA module (use Class type – the standard module type)
            int moduleIndex = wb.VbaProject.Modules.Add(VbaModuleType.Class, "DemoModule");
            VbaModule module = wb.VbaProject.Modules[moduleIndex];
            module.Codes =
                "Sub HelloWorld()\n" +
                "    MsgBox \"Hello from VBA!\"\n" +
                "End Sub";

            // Save the workbook with the module
            wb.Save(tempPath, SaveFormat.Xlsm);
            Console.WriteLine($"Workbook with VBA module saved to: {tempPath}");

            // -----------------------------------------------------------------
            // 2. Protect the VBA project (lock for viewing) with a password.
            // -----------------------------------------------------------------
            // Reload to work on a fresh instance
            wb = new Workbook(tempPath);
            string password = "SecretPwd123";

            // Protect and lock for viewing
            wb.VbaProject.Protect(true, password); // true => lock for viewing

            // Save the protected workbook
            wb.Save(protectedPath, SaveFormat.Xlsm);
            Console.WriteLine($"Protected workbook saved to: {protectedPath}");

            // -----------------------------------------------------------------
            // 3. Attempt to read the VBA code after protection.
            // -----------------------------------------------------------------
            if (!File.Exists(protectedPath))
                throw new FileNotFoundException("Protected workbook not found.", protectedPath);

            Workbook protectedWb = new Workbook(protectedPath);
            VbaProject vbaProj = protectedWb.VbaProject;

            Console.WriteLine("\n--- Protection Status ---");
            Console.WriteLine($"IsProtected: {vbaProj.IsProtected}");
            Console.WriteLine($"IsLockedForView: {vbaProj.IsLockedForView}");

            // Try to read the code of the first module
            try
            {
                VbaModule protectedModule = vbaProj.Modules[0];
                string code = protectedModule.Codes; // May be empty or throw
                if (string.IsNullOrEmpty(code))
                {
                    Console.WriteLine("\nVBA code is not visible after protection (as expected).");
                }
                else
                {
                    Console.WriteLine("\nVBA code was read (unexpected):");
                    Console.WriteLine(code);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("\nException while reading VBA code (protection enforced):");
                Console.WriteLine(ex.Message);
            }

            // -----------------------------------------------------------------
            // 4. Demonstrate that unprotecting restores code visibility.
            // -----------------------------------------------------------------
            // Unprotect the project (provide the same password)
            vbaProj.Protect(false, password); // false => do not lock for viewing, password removes protection
            protectedWb.Save(protectedPath, SaveFormat.Xlsm); // overwrite with unprotected version

            // Reload and read the code again
            Workbook unprotectedWb = new Workbook(protectedPath);
            VbaModule unprotectedModule = unprotectedWb.VbaProject.Modules[0];
            Console.WriteLine("\n--- After Unprotecting ---");
            Console.WriteLine($"IsProtected: {unprotectedWb.VbaProject.IsProtected}");
            Console.WriteLine($"IsLockedForView: {unprotectedWb.VbaProject.IsLockedForView}");
            Console.WriteLine("VBA code is now visible:");
            Console.WriteLine(unprotectedModule.Codes);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}
