// Title: C# example: Log a warning instead of adding custom document properties to immutable workbook metadata with Aspose.Cells
// Common Searches: how to prevent adding custom document properties to a read‑only workbook using Aspose.Cells C# | log warning when trying to modify WorkbookMetadata in Aspose.Cells .NET | Aspose.Cells guard for immutable workbook metadata example | C# code to detect and warn on custom property addition to an Aspose.Cells workbook | prevent changes to application metadata in Aspose.Cells .NET
// Tags: csharp aspocells metadata read‑only enforcement | log warning on workbook custom property addition | aspocells workbookmetadata immutable handling | csharp prevent document property changes aspocells | aspocells custom document property guard

using System;
using Aspose.Cells;
using Aspose.Cells.Metadata;
using Aspose.Cells.Properties;

namespace AsposeCellsMetadataGuard
{
    // The sample defines a simple Logger that writes yellow‑colored warnings and an ImmutableMetadataGuard with overloads for Workbook and WorkbookMetadata. Both overloads log a warning instead of modifying custom document properties, treating the workbook's application metadata as read‑only. The demo shows guarded attempts that produce warnings and leave the metadata unchanged, contrasts this with an unguarded direct addition that bypasses the warning, and cleans up a temporary file.
    public static class Logger
    {
        public static void Warn(string message)
        {
            Console.ForegroundColor = ConsoleColor.Yellow;
            Console.WriteLine($"WARNING: {message}");
            Console.ResetColor();
        }
    }

    /// <summary>
    /// Helper class that centralises all attempts to modify application‑level metadata.
    /// The class treats metadata as immutable – it only logs a warning and does **not**
    /// actually perform the modification.
    /// </summary>
    public static class ImmutableMetadataGuard
    {
        /// <summary>
        /// Attempts to add a custom document property to a WorkbookMetadata instance.
        /// Because the application metadata is considered immutable, this method only logs a warning.
        /// </summary>
        /// <param name="metadata">The WorkbookMetadata object (may be null).</param>
        /// <param name="name">The name of the property to add.</param>
        /// <param name="value">The value of the property.</param>
        public static void AddCustomProperty(WorkbookMetadata metadata, string name, object value)
        {
            Logger.Warn($"Attempt to modify immutable workbook metadata: Add custom property '{name}'.");
            // No modification is performed – metadata is treated as read‑only.
        }

        /// <summary>
        /// Attempts to add a custom document property to a Workbook instance.
        /// Because the application metadata is considered immutable, this method only logs a warning.
        /// </summary>
        /// <param name="workbook">The Workbook object (may be null).</param>
        /// <param name="name">The name of the property to add.</param>
        /// <param name="value">The value of the property.</param>
        public static void AddCustomProperty(Workbook workbook, string name, object value)
        {
            Logger.Warn($"Attempt to modify immutable workbook metadata: Add custom property '{name}'.");
            // No modification is performed – metadata is treated as read‑only.
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a simple workbook – this is the normal entry point for
            //    Aspose.Cells operations.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue("Sample data");

            // -----------------------------------------------------------------
            // 2. Demonstrate the guarded way of adding a custom document property.
            //    The guard logs a warning and does NOT modify the metadata.
            // -----------------------------------------------------------------
            ImmutableMetadataGuard.AddCustomProperty(workbook, "Author", "John Doe");
            // The workbook still has no custom property called "Author".
            Console.WriteLine("Custom property 'Author' added via guard? " +
                (workbook.CustomDocumentProperties["Author"] != null));

            // -----------------------------------------------------------------
            // 3. Demonstrate the same guard for WorkbookMetadata (metadata that can
            //    be loaded/saved separately from the workbook content).
            // -----------------------------------------------------------------
            // Prepare a temporary file so we have something to load metadata from.
            const string tempFile = "TempWorkbook.xlsx";
            workbook.Save(tempFile, SaveFormat.Xlsx);

            // Load metadata using the Metadata API.
            MetadataOptions metaOptions = new MetadataOptions(MetadataType.DocumentProperties);
            WorkbookMetadata metadata = new WorkbookMetadata(tempFile, metaOptions);

            // Attempt to modify metadata via the guard.
            ImmutableMetadataGuard.AddCustomProperty(metadata, "Version", "1.0");

            // Verify that the property was NOT added.
            bool versionExists = metadata.CustomDocumentProperties["Version"] != null;
            Console.WriteLine($"Custom property 'Version' added via guard? {versionExists}");

            // -----------------------------------------------------------------
            // 4. Show what happens when the *un‑guarded* API is used.
            //    This will NOT trigger our warning because the guard is bypassed.
            // -----------------------------------------------------------------
            try
            {
                workbook.CustomDocumentProperties.Add("UnGuardedProp", 123);
                Console.WriteLine("Un‑guarded property added successfully (no warning logged).");
            }
            catch (Exception ex)
            {
                // If the library ever makes the collection read‑only, we will see an exception.
                Console.WriteLine($"Exception while adding un‑guarded property: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 5. Clean up temporary file.
            // -----------------------------------------------------------------
            try
            {
                if (System.IO.File.Exists(tempFile))
                    System.IO.File.Delete(tempFile);
            }
            catch
            {
                // Ignored – not critical for the demo.
            }

            Console.WriteLine("Demo completed. Check the console output for warning messages.");
        }
    }
}
