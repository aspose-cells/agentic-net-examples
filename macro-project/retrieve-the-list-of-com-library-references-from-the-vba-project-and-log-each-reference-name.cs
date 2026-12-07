// Title: How to list COM library references in a VBA project of an .xlsm workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells enumerate VBA project COM references in macro-enabled workbook | retrieve VBA COM library list from .xlsm file using Aspose.Cells API | list registered COM references in Aspose.Cells VbaProject with C# | read VBA project references from Excel macro file programmatically Aspose.Cells | Aspose.Cells get VbaProject reference names C# example
// Tags: Aspose.Cells enumerate VBA COM references | C# read VbaProject reference collection | macro-enabled workbook COM library listing | Aspose.Cells VbaProject reference enumeration | retrieve VBA project libraries .xlsm

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaReferenceLister
{
    // The sample creates a temporary .xlsm workbook, adds a COM library reference (stdole) if missing, saves and reloads the file, then iterates through workbook.VbaProject.References to output each reference name, and finally deletes the temporary file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for temporary macro-enabled workbook
            string tempPath = Path.Combine(Path.GetTempPath(), "TempVbaRefs.xlsm");

            try
            {
                // 1. Create a new workbook (default format is .xlsx)
                Workbook workbook = new Workbook();

                // 2. Ensure the workbook has a VBA project by saving as a macro-enabled file
                workbook.Save(tempPath, SaveFormat.Xlsm);

                // 3. Reload the workbook so that the VBA project is initialized
                workbook = new Workbook(tempPath);

                // 4. Add a COM library reference to the VBA project (example: stdole)
                // The libid string is taken from the Aspose.Cells documentation example.
                string referenceName = "stdole";
                string libId = "*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\system32\\stdole2.tlb#OLE Automation";

                // Add the reference if it does not already exist
                bool alreadyExists = false;
                foreach (VbaProjectReference existingRef in workbook.VbaProject.References)
                {
                    if (string.Equals(existingRef.Name, referenceName, StringComparison.OrdinalIgnoreCase))
                    {
                        alreadyExists = true;
                        break;
                    }
                }

                if (!alreadyExists)
                {
                    workbook.VbaProject.References.AddRegisteredReference(referenceName, libId);
                }

                // 5. Save the workbook again to persist the reference
                workbook.Save(tempPath, SaveFormat.Xlsm);

                // 6. Reload the workbook to read back the references
                workbook = new Workbook(tempPath);

                // 7. Retrieve the list of COM library references from the VBA project
                VbaProjectReferenceCollection references = workbook.VbaProject.References;

                Console.WriteLine("COM library references in the VBA project:");
                if (references == null || references.Count == 0)
                {
                    Console.WriteLine("  (No references found)");
                }
                else
                {
                    foreach (VbaProjectReference reference in references)
                    {
                        // The VbaProjectReference class exposes a Name property that holds the reference name.
                        // If the property name differs, adjust accordingly.
                        Console.WriteLine($"  - {reference.Name}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up temporary file
                if (File.Exists(tempPath))
                {
                    try { File.Delete(tempPath); } catch { /* ignore cleanup errors */ }
                }
            }
        }
    }
}
