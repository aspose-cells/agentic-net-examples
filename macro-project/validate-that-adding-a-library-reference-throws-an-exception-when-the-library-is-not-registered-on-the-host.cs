// Title: Validate that adding an unregistered VBA library reference throws an exception with Aspose.Cells VbaProject in C#
// Common Searches: catch CellsException when adding a non‑existent VBA reference using Aspose.Cells VbaProject C# | how to test unregistered COM library reference error in macro‑enabled workbook with Aspose.Cells | Aspose.Cells AddRegisteredReference invalid libid exception handling example | verify VBA reference registration failure in .xlsm file using Aspose.Cells .NET | C# code to trigger exception for missing VBA library reference in Aspose.Cells
// Tags: Aspose.Cells VbaProject AddRegisteredReference error handling | unregistered VBA library reference exception C# | macro-enabled workbook VBA reference validation | CellsException handling for invalid COM library | testing VBA reference registration with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The example creates a temporary .xlsm workbook, loads it to ensure a VbaProject exists, attempts to add a registered reference using a deliberately fake library ID, catches the expected CellsException (or any exception) indicating the library is not registered, saves the workbook without the invalid reference, and cleans up the temporary file.
class Program
{
    static void Main()
    {
        // Create a temporary macro-enabled workbook to ensure a VBA project exists.
        string tempPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsm");

        try
        {
            // 1. Create an empty workbook and save it as .xlsm (macro-enabled).
            Workbook wb = new Workbook();
            wb.Save(tempPath, SaveFormat.Xlsm);

            // 2. Reload the workbook so that the VBA project is initialized.
            Workbook macroWb = new Workbook(tempPath);

            // Verify that the VBA project is present.
            if (macroWb.VbaProject == null)
            {
                Console.WriteLine("Failed to create a VBA project.");
                return;
            }

            // 3. Attempt to add a reference to a library that is NOT registered on the host.
            //    This should throw an exception (typically CellsException).
            try
            {
                // Use obviously invalid libid and name.
                string fakeName = "NonExistentLib";
                string fakeLibId = "*\\G{FFFFFFFF-FFFF-FFFF-FFFF-FFFFFFFFFFFF}#0.0#0#C:\\FakePath\\nonexistent.tlb#Fake Library";

                int refIndex = macroWb.VbaProject.References.AddRegisteredReference(fakeName, fakeLibId);
                // If we reach this line, the library was (unexpectedly) added.
                Console.WriteLine($"Unexpectedly succeeded in adding reference. Index: {refIndex}");
            }
            catch (CellsException ex)
            {
                // Expected path: the library is not registered, so an exception is thrown.
                Console.WriteLine("Caught expected CellsException when adding an unregistered library reference:");
                Console.WriteLine($"Message: {ex.Message}");
            }
            catch (Exception ex)
            {
                // Any other exception type is also acceptable for the test.
                Console.WriteLine("Caught expected exception when adding an unregistered library reference:");
                Console.WriteLine($"Message: {ex.Message}");
            }

            // Optionally, save the workbook (without the invalid reference) to verify it remains usable.
            string outputPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "VbaReferenceTest_Output.xlsm");
            try
            {
                macroWb.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
        finally
        {
            // Clean up the temporary file.
            if (File.Exists(tempPath))
            {
                try { File.Delete(tempPath); } catch { /* ignore cleanup errors */ }
            }
        }
    }
}
