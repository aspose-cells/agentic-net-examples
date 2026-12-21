// Title: How to batch apply a custom GlobalizationSettings class to all .xlsx workbooks in a folder using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells batch update globalization settings for multiple Excel files | apply custom GlobalizationSettings to every workbook in a directory with Aspose.Cells | automate localization of boolean and error strings in .xlsx files using Aspose.Cells | process all Excel files in a folder with custom globalization in Aspose.Cells .NET | script to set custom error value strings for a collection of workbooks using Aspose.Cells
// Tags: globalization settings batch processing Aspose.Cells | custom boolean value localization C# | override Excel error messages Aspose.Cells | bulk .xlsx workbook modification .NET | folder-wide workbook globalization automation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Settings;

namespace AsposeCellsBatchGlobalization
{
    // Custom globalization settings – you can override any members you need.
    // This example overrides boolean and error value strings, but you can add more overrides.
    // The C# program validates input arguments, enumerates every .xlsx file in a specified folder, loads each workbook with Aspose.Cells, assigns a CustomGlobalizationSettings instance that overrides boolean and error string representations, optionally recalculates formulas, and saves the updated workbook to an output folder (or in‑place), enabling batch localization of Excel content.
    public class CustomGlobalizationSettings : GlobalizationSettings
    {
        // Example: Localize boolean values.
        public override string GetBooleanValueString(bool value)
        {
            return value ? "TRUE (Localized)" : "FALSE (Localized)";
        }

        // Example: Localize Excel error strings.
        public override string GetErrorValueString(string error)
        {
            return error switch
            {
                "#NAME?" => "#NAME? (L)",
                "#DIV/0!" => "#DIV/0! (L)",
                "#REF!" => "#REF! (L)",
                "#VALUE!" => "#VALUE! (L)",
                "#N/A" => "#N/A (L)",
                "#NUM!" => "#NUM! (L)",
                "#NULL!" => "#NULL! (L)",
                _ => base.GetErrorValueString(error)
            };
        }

        // You can override additional methods such as GetTextOfAll, GetTextOfGrandTotal, etc.
        // For brevity, only a couple of overrides are shown.
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments.
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Usage: AsposeCellsBatchGlobalization <inputFolder> [outputFolder]");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args.Length == 2 ? args[1] : inputFolder; // default to in‑place if not provided.

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Could not create output folder \"{outputFolder}\". {ex.Message}");
                    return;
                }
            }

            // Process each workbook file in the input folder (including subfolders if desired).
            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (workbookFiles.Length == 0)
            {
                Console.WriteLine("No .xlsx files found in the specified folder.");
                return;
            }

            Console.WriteLine($"Found {workbookFiles.Length} workbook(s). Starting processing...");

            foreach (string filePath in workbookFiles)
            {
                string fileName = Path.GetFileName(filePath);
                string outputPath = Path.Combine(outputFolder, fileName);

                try
                {
                    // Load the workbook.
                    using (Workbook workbook = new Workbook(filePath))
                    {
                        // Apply the custom globalization settings.
                        workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings();

                        // Optionally, you can force a calculation to ensure formulas respect the new settings.
                        workbook.CalculateFormula();

                        // Save the workbook (overwrites if input and output folders are the same).
                        workbook.Save(outputPath, SaveFormat.Xlsx);
                    }

                    Console.WriteLine($"Successfully processed: {fileName}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process {fileName}: {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }
    }
}
