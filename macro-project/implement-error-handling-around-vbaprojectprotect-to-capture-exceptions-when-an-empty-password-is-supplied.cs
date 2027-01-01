// Title: C# try‑catch example for handling empty‑password exception when protecting a VBA project with Aspose.Cells
// Common Searches: how to catch Aspose.Cells VbaProject.Protect exception when password is empty in C# | C# error handling for empty password while protecting VBA project using Aspose.Cells | Aspose.Cells protect VBA project throws exception on empty password example | protect VBA project in macro‑enabled workbook with Aspose.Cells and handle invalid password | exception handling for VbaProject.Protect islockedForViewing true empty password C#
// Tags: VbaProject.Protect exception handling C# | Aspose.Cells VBA project protection error | protect VBA project with empty password Aspose.Cells | macro-enabled workbook VBA protection C# | try-catch Aspose.Cells VbaProject.Protect

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaProjectProtectDemo
{
    // The sample creates a temporary XLSM workbook to ensure a VBA project exists, then demonstrates how to wrap VbaProject.Protect in a try‑catch block to capture the exception thrown when an empty password is supplied. It also shows proper protection with a valid password, saves the workbook to the desktop, and includes error handling for the save operation.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            string outputPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "VbaProjectProtected.xlsm");

            // -----------------------------------------------------------------
            // 1. Create a new workbook and ensure it has a VBA project.
            //    A VBA project is only created when the workbook is saved as a
            //    macro‑enabled format (XLSM) and then reloaded.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Save as a temporary macro‑enabled file to force creation of VbaProject
            string tempPath = Path.GetTempFileName().Replace(".tmp", ".xlsm");
            workbook.Save(tempPath, SaveFormat.Xlsm);

            // Reload the workbook so that VbaProject is available
            workbook = new Workbook(tempPath);
            File.Delete(tempPath); // clean up the temporary file

            // -----------------------------------------------------------------
            // 2. Attempt to protect the VBA project with an empty password.
            //    According to Aspose.Cells documentation, providing an empty
            //    password when islockedForViewing is true will raise an exception.
            //    We capture that exception and display a friendly message.
            // -----------------------------------------------------------------
            try
            {
                // The first argument indicates whether the project is locked for viewing.
                // Setting it to true while providing an empty password triggers an error.
                Console.WriteLine("Attempting to protect VBA project with an empty password...");
                workbook.VbaProject.Protect(islockedForViewing: true, password: string.Empty);
                Console.WriteLine("Protection succeeded (unexpected).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Caught exception while protecting with empty password:");
                Console.WriteLine($"Message: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 3. Properly protect the VBA project with a non‑empty password.
            // -----------------------------------------------------------------
            try
            {
                string password = "SecurePass123";
                Console.WriteLine($"Protecting VBA project with password \"{password}\"...");
                workbook.VbaProject.Protect(islockedForViewing: true, password: password);
                Console.WriteLine("VBA project protected successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected error during proper protection:");
                Console.WriteLine($"Message: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 4. Save the workbook and clean up.
            // -----------------------------------------------------------------
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to save the workbook:");
                Console.WriteLine($"Message: {ex.Message}");
            }
            finally
            {
                workbook.Dispose();
            }

            Console.WriteLine("Demo completed. Press any key to exit.");
            Console.ReadKey();
        }
    }
}
