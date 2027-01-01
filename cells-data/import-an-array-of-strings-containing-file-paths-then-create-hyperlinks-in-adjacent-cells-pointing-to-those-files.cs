using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Array of file paths to be hyperlinked
            string[] filePaths = new string[]
            {
                @"C:\Docs\file1.pdf",
                @"C:\Docs\file2.docx",
                @"C:\Docs\file3.txt"
            };

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Loop through each file path
            for (int i = 0; i < filePaths.Length; i++)
            {
                // Write the file path in column A (zero‑based index)
                worksheet.Cells[i, 0].PutValue(filePaths[i]);

                // Write display text for the hyperlink in column B
                worksheet.Cells[i, 1].PutValue("Open File");

                // Add hyperlink only if the target file exists
                if (File.Exists(filePaths[i]))
                {
                    // Convert Windows path to a file URI (replace backslashes with forward slashes)
                    string fileUri = "file:///" + filePaths[i].Replace("\\", "/");

                    // Add a hyperlink to the cell in column B (firstRow, firstColumn, totalRows, totalColumns, address)
                    worksheet.Hyperlinks.Add(i, 1, 1, 1, fileUri);
                }
                else
                {
                    // Indicate missing file
                    worksheet.Cells[i, 1].PutValue("File not found");
                }
            }

            // Save the workbook to disk
            workbook.Save("Hyperlinks.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}