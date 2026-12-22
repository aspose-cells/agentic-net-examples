using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace WorkbookCustomPropertyComparer
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the two workbooks to compare
            string workbookPath1 = @"C:\Path\To\Workbook1.xlsx";
            string workbookPath2 = @"C:\Path\To\Workbook2.xlsx";

            // Verify that the input files exist
            if (!File.Exists(workbookPath1))
            {
                Console.WriteLine($"File not found: {workbookPath1}");
                return;
            }

            if (!File.Exists(workbookPath2))
            {
                Console.WriteLine($"File not found: {workbookPath2}");
                return;
            }

            try
            {
                // Load the workbooks
                Workbook wb1 = new Workbook(workbookPath1);
                Workbook wb2 = new Workbook(workbookPath2);

                // Retrieve custom property collections
                var props1 = wb1.CustomDocumentProperties;
                var props2 = wb2.CustomDocumentProperties;

                // Prepare a list to hold difference descriptions
                List<string> differences = new List<string>();

                // Create dictionaries for quick lookup (case‑insensitive)
                var dict1 = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                var dict2 = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);

                // Populate dictionary for workbook 1
                foreach (var prop in props1)
                {
                    dict1[prop.Name] = prop.Value;
                }

                // Populate dictionary for workbook 2
                foreach (var prop in props2)
                {
                    dict2[prop.Name] = prop.Value;
                }

                // Compare properties present in workbook 1
                foreach (var kvp in dict1)
                {
                    string name = kvp.Key;
                    object value1 = kvp.Value;

                    if (dict2.TryGetValue(name, out object value2))
                    {
                        // Property exists in both workbooks – compare values
                        if (!AreValuesEqual(value1, value2))
                        {
                            differences.Add($"Value mismatch for property '{name}': Workbook1 = '{value1}', Workbook2 = '{value2}'.");
                        }
                    }
                    else
                    {
                        // Property missing in workbook 2
                        differences.Add($"Property '{name}' exists in Workbook1 but not in Workbook2.");
                    }
                }

                // Check for properties present only in workbook 2
                foreach (var kvp in dict2)
                {
                    string name = kvp.Key;
                    if (!dict1.ContainsKey(name))
                    {
                        differences.Add($"Property '{name}' exists in Workbook2 but not in Workbook1.");
                    }
                }

                // Output the differences
                if (differences.Count == 0)
                {
                    Console.WriteLine("No differences found in custom property sets.");
                }
                else
                {
                    Console.WriteLine("Differences found:");
                    foreach (string diff in differences)
                    {
                        Console.WriteLine(diff);
                    }

                    // Optionally, write differences to a text file for auditing
                    string auditFilePath = @"C:\Path\To\Differences.txt";
                    try
                    {
                        // Ensure the directory exists
                        string auditDir = Path.GetDirectoryName(auditFilePath);
                        if (!string.IsNullOrEmpty(auditDir) && !Directory.Exists(auditDir))
                        {
                            Directory.CreateDirectory(auditDir);
                        }

                        File.WriteAllLines(auditFilePath, differences);
                        Console.WriteLine($"Differences have been written to: {auditFilePath}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to write audit file: {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing workbooks: {ex.Message}");
            }
        }

        // Helper method to compare property values considering possible types
        private static bool AreValuesEqual(object val1, object val2)
        {
            if (val1 == null && val2 == null) return true;
            if (val1 == null || val2 == null) return false;

            // Use invariant culture string comparison for simplicity
            return string.Equals(Convert.ToString(val1), Convert.ToString(val2), StringComparison.InvariantCulture);
        }
    }
}