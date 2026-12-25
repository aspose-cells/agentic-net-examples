using System;
using System.IO;
using Aspose.Cells;

namespace MergeWithTimestamp
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Usage:
        ///   MergeWithTimestamp.exe output.xlsx input1.xlsx input2.xlsx [input3.xlsx ...]
        /// The program merges all input workbooks into a single workbook and adds a
        /// worksheet named "Timestamp" that records the exact date and time of the merge.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 3)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: MergeWithTimestamp.exe <output.xlsx> <input1.xlsx> <input2.xlsx> [more inputs...]");
                return;
            }

            string outputPath = args[0];
            string[] inputPaths = new string[args.Length - 1];
            Array.Copy(args, 1, inputPaths, 0, inputPaths.Length);

            // Verify that all input files exist before proceeding
            foreach (var path in inputPaths)
            {
                if (!File.Exists(path))
                {
                    Console.WriteLine($"Error: Input file not found - {path}");
                    return;
                }
            }

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to prepare output directory:");
                Console.WriteLine(ex.Message);
                return;
            }

            try
            {
                // Load the first workbook as the base workbook
                Workbook mergedWorkbook = new Workbook(inputPaths[0]);

                // Merge remaining workbooks
                for (int i = 1; i < inputPaths.Length; i++)
                {
                    Workbook sourceWorkbook;
                    try
                    {
                        sourceWorkbook = new Workbook(inputPaths[i]);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to load workbook '{inputPaths[i]}': {ex.Message}");
                        continue; // Skip this workbook and continue with others
                    }

                    // Copy each worksheet from the source workbook into the merged workbook
                    foreach (Worksheet srcSheet in sourceWorkbook.Worksheets)
                    {
                        // AddCopy expects the source sheet name, not the Worksheet object
                        mergedWorkbook.Worksheets.AddCopy(srcSheet.Name);
                    }
                }

                // Add a new worksheet for the timestamp
                const string timestampSheetName = "Timestamp";
                Worksheet timestampSheet = mergedWorkbook.Worksheets.Add(timestampSheetName);

                // Write header and timestamp values
                timestampSheet.Cells["A1"].PutValue("Merge Timestamp");
                timestampSheet.Cells["B1"].PutValue(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));

                // Optionally format the header cell (bold)
                Style headerStyle = mergedWorkbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                timestampSheet.Cells["A1"].SetStyle(headerStyle);

                // Auto-fit the columns for better appearance
                timestampSheet.AutoFitColumn(0);
                timestampSheet.AutoFitColumn(1);

                // Save the merged workbook
                mergedWorkbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Merge completed successfully. Output saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output full exception details for troubleshooting
                Console.WriteLine("An error occurred during the merge operation:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}