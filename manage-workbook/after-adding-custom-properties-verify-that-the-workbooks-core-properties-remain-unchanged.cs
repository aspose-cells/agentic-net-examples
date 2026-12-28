using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AsposeCellsCustomPropertyVerification
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook
                Workbook workbook = new Workbook();

                // 2. Set some core (built‑in) document properties to known values
                // These are considered the "core" properties of the workbook.
                workbook.BuiltInDocumentProperties["Author"].Value = "John Doe";
                workbook.BuiltInDocumentProperties["Title"].Value = "Sample Workbook";
                workbook.BuiltInDocumentProperties["Subject"].Value = "Demo of Core Property Verification";

                // Capture the original core property values in a dictionary for later comparison
                var originalCoreProperties = CaptureCoreProperties(workbook);

                // 3. Add custom document properties
                // Custom properties are stored separately from built‑in properties.
                CustomDocumentPropertyCollection customProps = workbook.CustomDocumentProperties;
                customProps.Add("Project", "Aspose.Cells Demo");
                customProps.Add("Version", "1.0.0");
                customProps.Add("Reviewed", true);
                customProps.Add("ReviewDate", DateTime.UtcNow);

                // 4. Verify that core properties have not changed after adding custom properties
                var afterAddCoreProperties = CaptureCoreProperties(workbook);
                bool allMatch = CompareCoreProperties(originalCoreProperties, afterAddCoreProperties, out List<string> mismatches);

                if (allMatch)
                {
                    Console.WriteLine("Verification succeeded: Core (built‑in) properties remain unchanged after adding custom properties.");
                }
                else
                {
                    Console.WriteLine("Verification FAILED: The following core properties have changed:");
                    foreach (var msg in mismatches)
                    {
                        Console.WriteLine("  - " + msg);
                    }
                    // Exit with non‑zero code to indicate failure
                    Environment.Exit(1);
                }

                // 5. Save the workbook (optional, just to demonstrate that the file is valid)
                string outputPath = "Workbook_With_CustomProperties.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
        }

        /// <summary>
        /// Captures a snapshot of the most common built‑in document properties.
        /// </summary>
        private static Dictionary<string, object> CaptureCoreProperties(Workbook wb)
        {
            var dict = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            BuiltInDocumentPropertyCollection builtIn = wb.BuiltInDocumentProperties;

            // List of properties we care about for this verification.
            // Add or remove names as needed.
            string[] propertyNames = new[]
            {
                "Author",
                "Title",
                "Subject",
                "Keywords",
                "Comments",
                "Last Author",
                "Creation Date",
                "Last Save Time",
                "Revision Number"
            };

            foreach (string name in propertyNames)
            {
                DocumentProperty prop = builtIn[name];
                // Some properties may be null if not set; store as null.
                dict[name] = prop?.Value;
            }

            return dict;
        }

        /// <summary>
        /// Compares two snapshots of core properties and returns true if they are identical.
        /// </summary>
        private static bool CompareCoreProperties(
            Dictionary<string, object> before,
            Dictionary<string, object> after,
            out List<string> mismatchedProperties)
        {
            mismatchedProperties = new List<string>();

            foreach (var kvp in before)
            {
                string name = kvp.Key;
                object beforeValue = kvp.Value;
                object afterValue = after.ContainsKey(name) ? after[name] : null;

                // Use Equals with null handling
                bool equal = (beforeValue == null && afterValue == null) ||
                             (beforeValue != null && beforeValue.Equals(afterValue));

                if (!equal)
                {
                    mismatchedProperties.Add(
                        $"Property \"{name}\": before = \"{beforeValue ?? "null"}\", after = \"{afterValue ?? "null"}\"");
                }
            }

            return mismatchedProperties.Count == 0;
        }
    }
}