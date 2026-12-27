using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsWorksheetInsertDemo
{
    class Program
    {
        /// <summary>
        /// Inserts a new worksheet immediately after a specified existing worksheet.
        /// Usage:
        ///   AsposeCellsWorksheetInsertDemo.exe <inputFilePath> <targetSheetName> <newSheetName> <outputFilePath>
        /// If arguments are omitted, a new workbook is created in memory.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                Workbook workbook;
                string targetSheetName;
                string newSheetName;
                string outputPath;

                if (args.Length >= 4)
                {
                    // Load existing workbook after verifying the file exists
                    string inputPath = args[0];
                    targetSheetName = args[1];
                    newSheetName = args[2];
                    outputPath = args[3];

                    if (!File.Exists(inputPath))
                    {
                        Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                        return;
                    }

                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // Create a fresh workbook with sample sheets for demonstration
                    Console.WriteLine("Insufficient arguments supplied. Creating a new workbook with sample sheets.");
                    workbook = new Workbook();
                    WorksheetCollection sheets = workbook.Worksheets;

                    // Add sample sheets
                    sheets[0].Name = "Summary";
                    sheets.Add("Data");
                    sheets.Add("Report");

                    targetSheetName = "Data";                     // default target
                    newSheetName = "InsertedAfterData";           // default new sheet name
                    outputPath = "InsertedWorkbook.xlsx";         // default output
                }

                WorksheetCollection worksheets = workbook.Worksheets;

                // Verify the target sheet exists
                Worksheet targetSheet = worksheets[targetSheetName];
                if (targetSheet == null)
                {
                    Console.WriteLine($"Error: Worksheet \"{targetSheetName}\" not found in the workbook.");
                    return;
                }

                // Determine the index of the target sheet
                int targetIndex = worksheets.IndexOf(targetSheet);
                if (targetIndex < 0)
                {
                    Console.WriteLine($"Error: Unable to determine index of worksheet \"{targetSheetName}\".");
                    return;
                }

                // Insert the new worksheet immediately after the target sheet
                int insertIndex = targetIndex + 1;
                Console.WriteLine($"Inserting new worksheet \"{newSheetName}\" after \"{targetSheetName}\" at index {insertIndex}.");

                // Insert a blank worksheet (type Worksheet) and then rename it
                Worksheet insertedSheet = worksheets.Insert(insertIndex, SheetType.Worksheet);
                insertedSheet.Name = newSheetName;

                // Optional: verify insertion
                Console.WriteLine($"Inserted worksheet name: {insertedSheet.Name}");
                Console.WriteLine($"Total worksheets after insertion: {worksheets.Count}");

                // Save the workbook
                Console.WriteLine($"Saving workbook to \"{outputPath}\"...");
                workbook.Save(outputPath);
                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}