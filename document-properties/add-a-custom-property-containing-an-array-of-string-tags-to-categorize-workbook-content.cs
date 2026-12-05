// Title: Add a JSON‑style string array custom document property for tags to an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to store a list of tags in a single custom document property with Aspose.Cells C# | Aspose.Cells add or replace custom document property containing JSON string | read custom document property array value from an Excel file using Aspose.Cells .NET | remove existing custom property before adding a new one in an Aspose.Cells workbook | serialize string array to JSON format for Excel custom properties using Aspose.Cells
// Tags: custom document property addition Aspose.Cells | JSON string array storage in Excel custom property | custom property replacement Aspose.Cells | custom property retrieval Aspose.Cells | Excel workbook custom properties .NET

using System;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace AsposeCellsCustomTagDemo
{
    // The example creates a workbook, serializes a string array of tags into a JSON‑like array string, adds or replaces a custom document property named "Tags" via the Aspose.Cells CustomDocumentPropertyCollection, saves the file, then reloads it to read and parse the stored tags.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare the tag collection.
                // -----------------------------------------------------------------
                string[] tags = args.Length > 0
                    ? args
                    : new[] { "Finance", "Quarterly", "Confidential" };

                // Convert the string array to a single string representation.
                // Aspose.Cells does not support array‑typed custom properties,
                // so we store the tags as a JSON‑style array string.
                string tagsSerialized = "[" + string.Join(", ", tags.Select(t => $"\"{EscapeForJson(t)}\"")) + "]";

                // -----------------------------------------------------------------
                // 2. Create a new workbook and add some sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Category");
                cells["A2"].PutValue("Revenue");
                cells["B2"].PutValue(125000);
                cells["A3"].PutValue("Expense");
                cells["B3"].PutValue(83000);
                cells["A4"].PutValue("Net");
                cells["B4"].Formula = "=B2-B3";

                // Calculate formulas so that B4 has a value.
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 3. Add the custom document property that holds the tags.
                // -----------------------------------------------------------------
                // Access the custom document property collection.
                CustomDocumentPropertyCollection customProps = workbook.Worksheets.CustomDocumentProperties;

                // If a property with the same name already exists, remove it first.
                if (customProps.Contains("Tags"))
                {
                    // The collection inherits from CollectionBase, so we can remove by index.
                    // Find the index of the existing property.
                    int existingIndex = -1;
                    for (int i = 0; i < customProps.Count; i++)
                    {
                        if (string.Equals(customProps[i].Name, "Tags", StringComparison.OrdinalIgnoreCase))
                        {
                            existingIndex = i;
                            break;
                        }
                    }
                    if (existingIndex >= 0)
                    {
                        customProps.RemoveAt(existingIndex);
                    }
                }

                // Add the new property as a string.
                customProps.Add("Tags", tagsSerialized);

                // -----------------------------------------------------------------
                // 4. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "TaggedWorkbook.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");

                // -----------------------------------------------------------------
                // 5. Demonstrate reading back the property and parsing the tags.
                // -----------------------------------------------------------------
                // Reload the workbook to prove persistence.
                Workbook loadedWorkbook = new Workbook(outputPath);
                CustomDocumentPropertyCollection loadedProps = loadedWorkbook.Worksheets.CustomDocumentProperties;

                if (loadedProps.Contains("Tags"))
                {
                    DocumentProperty tagsProp = loadedProps["Tags"];
                    string storedValue = tagsProp.Value?.ToString() ?? string.Empty;
                    Console.WriteLine($"Stored Tags Property: {storedValue}");

                    // Simple parser for the JSON‑like array we stored.
                    string[] parsedTags = ParseJsonArrayString(storedValue);
                    Console.WriteLine("Parsed Tags:");
                    foreach (string tag in parsedTags)
                    {
                        Console.WriteLine($" - {tag}");
                    }
                }
                else
                {
                    Console.WriteLine("The 'Tags' custom property was not found in the loaded workbook.");
                }
            }
            catch (Exception ex)
            {
                // Log the full exception details – never hide failures.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
        }

        /// <summary>
        /// Escapes a string for safe inclusion inside a JSON string literal.
        /// Only a minimal set of characters is escaped because the tags are expected
        /// to be simple identifiers.
        /// </summary>
        private static string EscapeForJson(string value)
        {
            return value
                .Replace("\\", "\\\\")
                .Replace("\"", "\\\"");
        }

        /// <summary>
        /// Parses a JSON‑like array string of the form ["tag1", "tag2", ...]
        /// into a string array. This is a lightweight parser that does not
        /// depend on external JSON libraries, keeping the demo self‑contained.
        /// </summary>
        private static string[] ParseJsonArrayString(string jsonArray)
        {
            if (string.IsNullOrWhiteSpace(jsonArray))
                return Array.Empty<string>();

            // Trim surrounding brackets.
            string trimmed = jsonArray.Trim();
            if (trimmed.StartsWith("[") && trimmed.EndsWith("]"))
                trimmed = trimmed.Substring(1, trimmed.Length - 2);

            // Split on commas that are not inside quotes.
            var parts = trimmed.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
            return parts
                .Select(p => p.Trim())
                .Select(p =>
                {
                    // Remove surrounding quotes if present.
                    if (p.StartsWith("\"") && p.EndsWith("\"") && p.Length >= 2)
                        p = p.Substring(1, p.Length - 2);
                    // Unescape escaped quotes and backslashes.
                    return p.Replace("\\\"", "\"").Replace("\\\\", "\\");
                })
                .Where(p => p.Length > 0)
                .ToArray();
        }
    }
}
