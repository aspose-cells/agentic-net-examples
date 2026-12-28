using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed or pass via command‑line arguments
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Rename named ranges that contain "Old" (workbook‑level and worksheet‑level)
            RenameNames(workbook.Worksheets.Names);

            // Recalculate all formulas so they reflect the new names
            workbook.CalculateFormula();

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    /// <summary>
    /// Renames every name in the collection that contains the substring "Old"
    /// by replacing it with "New". Handles possible name collisions gracefully.
    /// </summary>
    /// <param name="names">The NameCollection to process.</param>
    private static void RenameNames(NameCollection names)
    {
        if (names == null) return;

        // Gather the names that need to be changed first – modifying the collection
        // while iterating can cause undefined behavior.
        List<Name> candidates = new List<Name>();
        foreach (Name n in names)
        {
            if (!string.IsNullOrEmpty(n.Text) && n.Text.Contains("Old"))
            {
                candidates.Add(n);
            }
        }

        foreach (Name n in candidates)
        {
            string newName = n.Text.Replace("Old", "New");

            // Check for an existing name with the target identifier
            bool exists = false;
            foreach (Name existing in names)
            {
                if (existing.Text.Equals(newName, StringComparison.OrdinalIgnoreCase))
                {
                    exists = true;
                    break;
                }
            }

            if (exists)
            {
                Console.WriteLine($"Skipping rename of \"{n.Text}\" because \"{newName}\" already exists.");
                continue;
            }

            Console.WriteLine($"Renaming \"{n.Text}\" to \"{newName}\".");
            n.Text = newName;
        }
    }
}