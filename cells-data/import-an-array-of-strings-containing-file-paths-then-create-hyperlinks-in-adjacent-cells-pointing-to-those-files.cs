using System;
using System.IO;
using Aspose.Cells;

namespace HyperlinkFromFilePaths
{
    class Program
    {
        static void Main(string[] args)
        {
            // Array of file paths to be written into the worksheet.
            // Replace these sample paths with actual existing files on your system if needed.
            string[] filePaths = new string[]
            {
                @"C:\Temp\Document1.pdf",
                @"C:\Temp\Image1.png",
                @"C:\Temp\Report.xlsx",
                @"C:\Temp\Presentation.pptx"
            };

            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Write the file path into column A and create a hyperlink in column B.
                for (int i = 0; i < filePaths.Length; i++)
                {
                    string path = filePaths[i];

                    // Verify that the file exists to avoid runtime errors.
                    if (!File.Exists(path))
                    {
                        Console.WriteLine($"Warning: File not found – '{path}'. Skipping this entry.");
                        continue;
                    }

                    // Write the file path text in column A.
                    worksheet.Cells[i, 0].PutValue(path);

                    // Add a hyperlink that points to the same file in column B.
                    // Parameters: firstRow, firstColumn, totalRows, totalColumns, address
                    worksheet.Hyperlinks.Add(i, 1, 1, 1, path);

                    // Retrieve the newly added hyperlink and set a friendly display text.
                    Hyperlink link = worksheet.Hyperlinks[worksheet.Hyperlinks.Count - 1];
                    link.TextToDisplay = "Open File";
                }

                // Save the workbook to a file.
                string outputPath = "FilePathsWithHyperlinks.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}