// Title: Validate that AddRegisteredReference throws an exception for an unregistered VBA library in a macro‑enabled workbook using Aspose.Cells (C#)
// Common Searches: how to test AddRegisteredReference throws when library is not registered in Aspose.Cells C# | C# Aspose.Cells catch exception for invalid VBA reference libid | verify exception is raised adding non‑existent type library to VbaProjectReferenceCollection | Aspose.Cells VBA project add unregistered library error handling example | unit test for AddRegisteredReference with bogus libid in Aspose.Cells
// Tags: AddRegisteredReference exception handling | VbaProjectReferenceCollection invalid libid | Aspose.Cells VBA library validation | macro-enabled workbook VBA reference error | C# Aspose.Cells unregistered type library

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The sample creates a temporary macro‑enabled workbook, loads its VBA project, and attempts to add a library reference with an invalid libid using VbaProjectReferenceCollection.AddRegisteredReference. It expects and catches the resulting exception, demonstrating that Aspose.Cells correctly throws when the referenced VBA library is not registered on the host.
class Program
{
    static void Main()
    {
        // Path for a temporary macro‑enabled workbook
        string tempPath = Path.Combine(Path.GetTempPath(), "temp_macro.xlsm");

        try
        {
            // 1. Create an empty workbook
            Workbook wb = new Workbook();

            // 2. Save it as a macro‑enabled file to force creation of a VBA project
            wb.Save(tempPath, SaveFormat.Xlsm);

            // 3. Reload the workbook – now it contains a VBA project
            wb = new Workbook(tempPath);

            // Clean up the temporary file (the workbook is already loaded in memory)
            File.Delete(tempPath);

            // 4. Get the VBA project reference collection
            VbaProjectReferenceCollection references = wb.VbaProject.References;

            // 5. Attempt to add a reference that is NOT registered on the host.
            //    The libid string below is deliberately invalid.
            string bogusName = "NonExistentLib";
            string bogusLibId = "*\\G{FFFFFFFF-FFFF-FFFF-FFFF-FFFFFFFFFFFF}#0.0#0#C:\\FakePath\\nonexistent.tlb#Fake Library";

            Console.WriteLine("Attempting to add an unregistered library reference...");

            try
            {
                // This call is expected to throw an exception because the library cannot be found.
                int index = references.AddRegisteredReference(bogusName, bogusLibId);
                // If we reach this line, the SDK did not throw – treat it as a failure.
                Console.WriteLine("ERROR: No exception was thrown. Reference added at index " + index);
            }
            catch (Exception ex)
            {
                // Expected path – an exception should be thrown.
                Console.WriteLine("Expected exception caught:");
                Console.WriteLine($"{ex.GetType().FullName}: {ex.Message}");
                // Optionally, you can verify the exception type is CellsException
                // if (ex is CellsException) { ... }
            }
        }
        catch (Exception outerEx)
        {
            // Any unexpected error in the setup should be reported.
            Console.WriteLine("Unexpected error during test setup:");
            Console.WriteLine($"{outerEx.GetType().FullName}: {outerEx.Message}");
        }
    }
}
