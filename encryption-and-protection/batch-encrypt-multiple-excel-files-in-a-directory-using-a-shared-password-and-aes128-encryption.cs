using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Directory containing the original Excel files
        string sourceDirectory = @"C:\InputExcel";

        // Directory where encrypted files will be saved
        string destinationDirectory = @"C:\EncryptedExcel";

        // Shared password for all files
        string password = "SharedPassword";

        // Ensure the source directory exists
        if (!Directory.Exists(sourceDirectory))
        {
            Console.WriteLine($"Source directory does not exist: {sourceDirectory}");
            return;
        }

        // Ensure the destination folder exists
        Directory.CreateDirectory(destinationDirectory);

        try
        {
            // Process each Excel file in the source directory
            foreach (string filePath in Directory.GetFiles(sourceDirectory, "*.*", SearchOption.TopDirectoryOnly))
            {
                string extension = Path.GetExtension(filePath).ToLowerInvariant();

                // Skip non‑Excel files
                if (extension != ".xls" && extension != ".xlsx" && extension != ".xlsm")
                    continue;

                // Verify the source file exists before loading
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Source file not found: {filePath}");
                    continue;
                }

                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Set opening password
                    workbook.Settings.Password = password;

                    // Determine output format based on original extension
                    SaveFormat saveFormat = extension switch
                    {
                        ".xls" => SaveFormat.Excel97To2003,
                        ".xlsm" => SaveFormat.Xlsm,
                        _ => SaveFormat.Xlsx
                    };

                    // Determine the output file path
                    string fileName = Path.GetFileName(filePath);
                    string outputPath = Path.Combine(destinationDirectory, fileName);

                    // Save the workbook with the password applied
                    workbook.Save(outputPath, saveFormat);

                    Console.WriteLine($"Encrypted: {fileName}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine("All Excel files have been processed.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}