// Title: How to rename Excel named ranges that start with "Temp" by adding an "Archive_" prefix using Aspose.Cells for .NET (C#)
// Common Searches: C# code to prepend "Archive_" to Excel named ranges beginning with Temp using Aspose.Cells | Rename Temp named ranges in a workbook with Aspose.Cells .NET loop | Aspose.Cells rename named range conditionally based on name prefix | Iterate NameCollection and change Name.Text property in C# Aspose.Cells | Avoid duplicate named range names when renaming with Aspose.Cells
// Tags: named range prefixing Aspose.Cells .NET | Temp to Archive_ rename logic C# | NameCollection loop Aspose.Cells | Excel named range conflict detection Aspose.Cells | modify Name.Text property C#

using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace RenameTempNamedRanges
{
    // The example loads an Excel workbook with Aspose.Cells, loops through its NameCollection, and for each named range whose Text starts with "Temp" (case‑insensitive) it prepends "Archive_" while checking for existing conflicts, then saves the updated workbook to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input workbook path and output workbook path
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: RenameTempNamedRanges.exe <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at \"{inputPath}\"");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the collection of defined names (named ranges)
                NameCollection names = workbook.Worksheets.Names;

                bool anyRenamed = false;

                // Iterate through the collection using a for‑loop because the collection may change during renaming
                for (int i = 0; i < names.Count; i++)
                {
                    Name name = names[i];

                    // Guard against null or empty name text
                    if (string.IsNullOrEmpty(name?.Text))
                        continue;

                    // Check if the name starts with "Temp" (case‑insensitive)
                    if (name.Text.StartsWith("Temp", StringComparison.OrdinalIgnoreCase))
                    {
                        string newName = "Archive_" + name.Text;

                        // Ensure the new name does not already exist to avoid a conflict
                        if (names.Any(n => n.Text.Equals(newName, StringComparison.OrdinalIgnoreCase)))
                        {
                            Console.WriteLine($"Skipping rename of \"{name.Text}\" because target name \"{newName}\" already exists.");
                            continue;
                        }

                        // Rename using the Text property
                        Console.WriteLine($"Renaming \"{name.Text}\" to \"{newName}\"");
                        name.Text = newName;
                        anyRenamed = true;
                    }
                }

                if (anyRenamed)
                {
                    // Ensure the output directory exists
                    string outputDir = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    // Save the modified workbook
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved successfully to \"{outputPath}\"");
                }
                else
                {
                    Console.WriteLine("No named ranges beginning with \"Temp\" were found; no changes made.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
