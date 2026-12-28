using System;
using System.IO;
using Aspose.Cells;

namespace NamedRangeCommenter
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expects two command‑line arguments:
        /// 1. Path to the input Excel workbook.
        /// 2. Path where the modified workbook will be saved.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: NamedRangeCommenter <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: \"{inputPath}\"");
                return;
            }

            Workbook workbook;
            try
            {
                // Load the workbook. Any format supported by Aspose.Cells can be used.
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Process all named ranges (both workbook‑ and worksheet‑scoped).
            try
            {
                AddCommentsToNames(workbook.Worksheets.Names, "Workbook");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while adding comments to names: {ex.Message}");
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with updated comments to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Adds a descriptive comment to each <see cref="Name"/> object in the collection.
        /// The comment includes a generic purpose statement and a placeholder for business rules.
        /// </summary>
        /// <param name="names">The collection of named ranges (workbook‑ or worksheet‑scoped).</param>
        /// <param name="scopeDescription">Human‑readable description of the scope for logging.</param>
        private static void AddCommentsToNames(NameCollection names, string scopeDescription)
        {
            if (names == null || names.Count == 0)
            {
                Console.WriteLine($"{scopeDescription}: No named ranges found.");
                return;
            }

            Console.WriteLine($"{scopeDescription}: Processing {names.Count} named range(s).");

            foreach (Name namedRange in names)
            {
                try
                {
                    // Build a comment based on the name. In a real scenario this would be driven
                    // by a metadata source (e.g., a database or configuration file). Here we
                    // generate a simple deterministic comment so the example works without external data.
                    string purpose = GetPurposeFromName(namedRange.Text);
                    string businessRules = GetBusinessRulesFromName(namedRange.Text);

                    string comment = $"Purpose: {purpose} Business Rules: {businessRules}";
                    namedRange.Comment = comment;

                    Console.WriteLine($"  - \"{namedRange.Text}\" comment set.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  - Failed to set comment for \"{namedRange.Text}\": {ex.Message}");
                }
            }
        }

        /// <summary>
        /// Derives a generic purpose description from the named range identifier.
        /// This method is intentionally simple; replace with real logic as needed.
        /// </summary>
        private static string GetPurposeFromName(string name)
        {
            if (string.IsNullOrWhiteSpace(name))
                return "Unnamed range.";

            // Simple keyword‑based heuristics.
            if (name.IndexOf("Sales", StringComparison.OrdinalIgnoreCase) >= 0)
                return "Holds sales figures for reporting.";
            if (name.IndexOf("Date", StringComparison.OrdinalIgnoreCase) >= 0)
                return "Contains date values used for calculations.";
            if (name.IndexOf("Total", StringComparison.OrdinalIgnoreCase) >= 0)
                return "Aggregates totals for a data set.";
            if (name.IndexOf("Lookup", StringComparison.OrdinalIgnoreCase) >= 0)
                return "Provides lookup table for VLOOKUP / INDEX‑MATCH.";
            // Default fallback.
            return "General purpose data range.";
        }

        /// <summary>
        /// Generates a placeholder business‑rule description based on the name.
        /// Replace with actual rule extraction in production code.
        /// </summary>
        private static string GetBusinessRulesFromName(string name)
        {
            if (string.IsNullOrWhiteSpace(name))
                return "No specific rules.";

            // Keyword‑based examples.
            if (name.IndexOf("Sales", StringComparison.OrdinalIgnoreCase) >= 0)
                return "Must be refreshed monthly; values cannot be negative.";
            if (name.IndexOf("Date", StringComparison.OrdinalIgnoreCase) >= 0)
                return "All dates must be within the fiscal year.";
            if (name.IndexOf("Total", StringComparison.OrdinalIgnoreCase) >= 0)
                return "Derived cells must not be edited manually.";
            if (name.IndexOf("Lookup", StringComparison.OrdinalIgnoreCase) >= 0)
                return "Lookup table must be sorted ascending by key.";
            // Default fallback.
            return "No explicit business rules defined.";
        }
    }
}