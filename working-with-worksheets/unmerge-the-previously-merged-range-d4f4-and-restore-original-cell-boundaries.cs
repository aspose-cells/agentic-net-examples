using System;
using System.IO;
using Aspose.Cells;

namespace UnmergeRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "merged.xlsx";
            const string outputFile = "unmerged_output.xlsx";

            // Apply license if you have one.
            // var license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            // Create a sample workbook if the input file does not exist.
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Input file \"{inputFile}\" not found. Creating a sample workbook with merged range D4:F4.");
                try
                {
                    CreateSampleWorkbookWithMergedRange(inputFile);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                    return;
                }
            }

            try
            {
                // Load the workbook containing the merged range.
                var workbook = new Workbook(inputFile);
                var worksheet = workbook.Worksheets[0]; // First worksheet.

                // Check whether D4 is part of a merged range.
                var startCell = worksheet.Cells["D4"];
                if (!startCell.IsMerged)
                {
                    Console.WriteLine("The range D4:F4 is not merged. No unmerge operation needed.");
                }
                else
                {
                    // Unmerge the range D4:F4.
                    var mergedRange = worksheet.Cells.CreateRange("D4", "F4");
                    mergedRange.UnMerge();

                    Console.WriteLine($"After UnMerge - Is D4 merged? {worksheet.Cells["D4"].IsMerged}");
                }

                // Save the workbook with unmerged cells.
                workbook.Save(outputFile);
                Console.WriteLine($"Workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook with a merged range D4:F4 and saves it to the specified path.
        /// </summary>
        /// <param name="path">The file path where the workbook will be saved.</param>
        private static void CreateSampleWorkbookWithMergedRange(string path)
        {
            var wb = new Workbook();
            var ws = wb.Worksheets[0];

            // Populate cells that will be merged.
            ws.Cells["D4"].PutValue("Merged Cell");
            ws.Cells["E4"].PutValue("Will be merged");
            ws.Cells["F4"].PutValue("Will be merged");

            // Merge the range D4:F4.
            var rangeToMerge = ws.Cells.CreateRange("D4", "F4");
            rangeToMerge.Merge();

            // Save the workbook.
            wb.Save(path);
            Console.WriteLine($"Sample workbook with merged range D4:F4 created at \"{path}\".");
        }
    }
}