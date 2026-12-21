// Title: Merge two Excel workbooks and recalculate all formulas with Aspose.Cells in C#
// Common Searches: Aspose.Cells C# combine two workbooks and recalculate formulas | How to recalculate formulas after merging Excel files using Aspose.Cells | C# code to merge Excel workbooks and update all formulas with Aspose.Cells | CalculateFormula after Combine method in Aspose.Cells .NET | Programmatically merge Excel workbooks and refresh formulas in C#
// Tags: Aspose.Cells Combine method workbook merge | CalculateFormula after workbook combine | C# merge Excel workbooks Aspose.Cells | recalculate all formulas .NET Aspose.Cells | save merged workbook as XLSX Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace MergeAndRecalculate
{
    // The example loads a primary and a secondary Excel workbook, merges the secondary into the primary using the Combine method, recalculates every formula in the merged workbook with CalculateFormula, and saves the resulting workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: MergeAndRecalculate <PrimaryWorkbookPath> <SecondaryWorkbookPath> <OutputWorkbookPath>");
                return;
            }

            string primaryPath = args[0];
            string secondaryPath = args[1];
            string outputPath = args[2];

            // Validate input files
            if (!File.Exists(primaryPath))
            {
                Console.WriteLine($"Error: Primary workbook not found at '{primaryPath}'.");
                return;
            }

            if (!File.Exists(secondaryPath))
            {
                Console.WriteLine($"Error: Secondary workbook not found at '{secondaryPath}'.");
                return;
            }

            try
            {
                // Load the primary workbook
                Workbook primaryWorkbook = new Workbook(primaryPath);
                Console.WriteLine($"Loaded primary workbook: '{primaryPath}' (Worksheets: {primaryWorkbook.Worksheets.Count})");

                // Load the secondary workbook
                Workbook secondaryWorkbook = new Workbook(secondaryPath);
                Console.WriteLine($"Loaded secondary workbook: '{secondaryPath}' (Worksheets: {secondaryWorkbook.Worksheets.Count})");

                // Merge the secondary workbook into the primary workbook using Combine
                primaryWorkbook.Combine(secondaryWorkbook);
                Console.WriteLine("Merge (Combine) completed successfully.");

                // Recalculate all formulas in the merged workbook
                primaryWorkbook.CalculateFormula();
                Console.WriteLine("All formulas recalculated.");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the merged and recalculated workbook
                primaryWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Merged workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output full exception details – do not hide failures.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
