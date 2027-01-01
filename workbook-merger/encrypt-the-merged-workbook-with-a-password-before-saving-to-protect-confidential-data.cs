using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Password that will protect the merged workbook
            const string protectionPassword = "StrongPassword123";

            // Input workbook file paths (ensure these files exist in the working directory)
            string[] inputFiles = { "input1.xlsx", "input2.xlsx", "input3.xlsx" };

            // Output file path
            const string outputFile = "merged_protected.xlsx";

            try
            {
                // Verify that at least one input file exists
                bool anyFileExists = false;
                foreach (var file in inputFiles)
                {
                    if (File.Exists(file))
                    {
                        anyFileExists = true;
                        break;
                    }
                }

                if (!anyFileExists)
                {
                    Console.WriteLine("Error: None of the specified input files were found.");
                    return;
                }

                // Create an empty workbook to hold the merged content
                Workbook mergedWorkbook = new Workbook();
                mergedWorkbook.Worksheets.Clear(); // Remove the default empty sheet

                // Iterate over each input file and copy its worksheets into the merged workbook
                foreach (string filePath in inputFiles)
                {
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"Warning: Input file \"{filePath}\" not found. Skipping.");
                        continue;
                    }

                    try
                    {
                        Console.WriteLine($"Loading workbook: {filePath}");
                        Workbook sourceWorkbook = new Workbook(filePath);

                        // Copy each worksheet from the source workbook
                        foreach (Worksheet srcSheet in sourceWorkbook.Worksheets)
                        {
                            // Add a copy of the source worksheet to the merged workbook
                            // Use the overload that accepts a sheet name
                            mergedWorkbook.Worksheets.AddCopy(srcSheet.Name);
                            Console.WriteLine($"  Copied worksheet \"{srcSheet.Name}\"");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing file \"{filePath}\": {ex.Message}");
                    }
                }

                if (mergedWorkbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: No worksheets were copied. Exiting without creating a file.");
                    return;
                }

                // Apply write protection with the specified password
                mergedWorkbook.Settings.WriteProtection.Password = protectionPassword;
                Console.WriteLine($"Applied write protection with password: \"{protectionPassword}\"");

                // Save the merged and protected workbook
                mergedWorkbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Merged workbook saved successfully to \"{outputFile}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}