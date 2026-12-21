// Title: Combine several JSON files into one XLSX workbook with a separate worksheet for each file using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells import multiple JSON files into separate worksheets | How to create an Excel workbook where each sheet corresponds to a JSON file using Aspose.Cells | Aspose.Cells JsonUtility merge JSON data into a single XLSX with sheet names derived from file names | Command‑line tool to convert multiple JSON files to one Excel file in .NET | Import JSON arrays as tables into Excel worksheets with Aspose.Cells
// Tags: Aspose.Cells JsonUtility import JSON data | combine JSON files into one Excel workbook | add new worksheet for each JSON source | name worksheet from JSON filename | ArrayAsTable setting for JSON import

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Utility;

namespace JsonToWorkbookMerger
{
    // The C# console program validates command‑line arguments, reads each supplied JSON file, and creates a new Workbook. It uses the default worksheet for the first file and adds additional worksheets for the rest, naming each sheet after the source file (truncated to 31 characters). JSON content is imported into the worksheet cells via JsonUtility with the ArrayAsTable option enabled, and the final workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: JsonToWorkbookMerger <outputWorkbookPath> <jsonFile1> [<jsonFile2> ...]");
                return;
            }

            string outputPath = args[0];
            List<string> jsonFiles = new List<string>(args.Length - 1);
            for (int i = 1; i < args.Length; i++)
            {
                jsonFiles.Add(args[i]);
            }

            // Verify that each JSON file exists
            foreach (var file in jsonFiles)
            {
                if (!File.Exists(file))
                {
                    Console.WriteLine($"Error: JSON file not found - {file}");
                    return;
                }
            }

            // Ensure the output directory exists
            try
            {
                string outDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create output directory: {ex.Message}");
                return;
            }

            // Create a new workbook
            Workbook workbook = new Workbook();

            // We'll use the first worksheet for the first JSON file,
            // then add additional worksheets for the remaining files.
            bool firstSheetUsed = false;

            foreach (var jsonFile in jsonFiles)
            {
                try
                {
                    string jsonContent = File.ReadAllText(jsonFile);

                    Worksheet worksheet;
                    if (!firstSheetUsed)
                    {
                        // Use the default worksheet that exists in a new workbook
                        worksheet = workbook.Worksheets[0];
                        firstSheetUsed = true;
                    }
                    else
                    {
                        // Add a new worksheet for subsequent JSON files
                        int index = workbook.Worksheets.Add();
                        worksheet = workbook.Worksheets[index];
                    }

                    // Name the worksheet after the JSON file (without extension)
                    string sheetName = Path.GetFileNameWithoutExtension(jsonFile);
                    if (sheetName.Length > 31)
                        sheetName = sheetName.Substring(0, 31);
                    worksheet.Name = sheetName;

                    // Import JSON data into the worksheet using JsonUtility
                    JsonLayoutOptions options = new JsonLayoutOptions
                    {
                        ArrayAsTable = true   // optional: import arrays as tables
                    };
                    JsonUtility.ImportData(jsonContent, worksheet.Cells, 0, 0, options);

                    Console.WriteLine($"Successfully imported '{jsonFile}' into worksheet '{sheetName}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process '{jsonFile}': {ex.Message}");
                }
            }

            // Save the merged workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
