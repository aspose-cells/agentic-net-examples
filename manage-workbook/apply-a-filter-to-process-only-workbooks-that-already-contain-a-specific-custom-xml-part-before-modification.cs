using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace CustomXmlPartFilterDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// The program scans a directory for Excel workbooks (*.xlsx) and processes only those
        /// that already contain a Custom XML Part with a specific ID.
        /// For each matching workbook, a new worksheet is added and a timestamp is written.
        /// The modified workbook is saved with a suffix "_processed" in the same directory.
        /// </summary>
        /// <param name="args">
        /// args[0] (optional) – Path to the directory containing workbooks.
        /// args[1] (optional) – The target Custom XML Part ID to filter on (GUID string).
        /// </param>
        static void Main(string[] args)
        {
            // Determine the folder to scan
            string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            // Target Custom XML Part ID (must match the ID stored in the part)
            // If not supplied via command line, a sample GUID is used.
            string targetCustomXmlPartId = args.Length > 1 ? args[1] : "2F087CB2-7CA8-43DA-B048-2E2F61F4936F";

            Console.WriteLine($"Scanning folder: {folderPath}");
            Console.WriteLine($"Looking for Custom XML Part with ID: {targetCustomXmlPartId}");
            Console.WriteLine();

            if (!Directory.Exists(folderPath))
            {
                Console.Error.WriteLine($"Error: The directory \"{folderPath}\" does not exist.");
                return;
            }

            string[] workbookFiles = Directory.GetFiles(folderPath, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (workbookFiles.Length == 0)
            {
                Console.WriteLine("No .xlsx files found in the specified directory.");
                return;
            }

            foreach (string filePath in workbookFiles)
            {
                Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");
                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Attempt to retrieve the custom XML part by ID
                    CustomXmlPart matchingPart = workbook.CustomXmlParts.SelectByID(targetCustomXmlPartId);

                    if (matchingPart == null)
                    {
                        Console.WriteLine("  -> Skipped (required Custom XML Part not present).");
                        continue; // Skip this workbook
                    }

                    // At this point the workbook contains the required custom XML part.
                    // Perform desired modifications. Example: add a new worksheet with a timestamp.
                    int newSheetIndex = workbook.Worksheets.Add();
                    Worksheet newSheet = workbook.Worksheets[newSheetIndex];
                    newSheet.Name = "Processed";

                    // Write some information into the new sheet
                    newSheet.Cells["A1"].PutValue("File processed on:");
                    newSheet.Cells["B1"].PutValue(DateTime.Now.ToString("u"));

                    // Optionally, demonstrate accessing the XML part data
                    string xmlContent = Encoding.UTF8.GetString(matchingPart.Data);
                    newSheet.Cells["A3"].PutValue("Custom XML Part Data:");
                    newSheet.Cells["A4"].PutValue(xmlContent);

                    // Save the modified workbook with a new name to avoid overwriting the original
                    string directory = Path.GetDirectoryName(filePath);
                    string filenameWithoutExt = Path.GetFileNameWithoutExtension(filePath);
                    string newFilePath = Path.Combine(directory, $"{filenameWithoutExt}_processed.xlsx");
                    workbook.Save(newFilePath, SaveFormat.Xlsx);

                    Console.WriteLine($"  -> Modified workbook saved as: {Path.GetFileName(newFilePath)}");
                }
                catch (Exception ex)
                {
                    // Report any errors but continue processing other files
                    Console.Error.WriteLine($"  !! Error processing \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }

                Console.WriteLine();
            }

            Console.WriteLine("Processing completed.");
        }
    }
}