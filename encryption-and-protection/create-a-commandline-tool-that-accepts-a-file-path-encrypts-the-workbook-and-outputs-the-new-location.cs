using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptor
{
    class Program
    {
        static void Main(string[] args)
        {
            // Verify that a file path was provided
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: WorkbookEncryptor <input-file-path>");
                return;
            }

            string inputPath = args[0];

            // Check if the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found - {inputPath}");
                return;
            }

            try
            {
                // Load the workbook from the specified path
                Workbook workbook = new Workbook(inputPath);

                // Set a password to encrypt the workbook (opening password)
                workbook.Settings.Password = "Password123";

                // Determine the output file path (adds "_encrypted" before the extension)
                string directory = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
                string extension = Path.GetExtension(inputPath);
                string outputPath = Path.Combine(directory, $"{fileNameWithoutExt}_encrypted{extension}");

                // Choose the appropriate SaveFormat based on the file extension
                SaveFormat format = SaveFormat.Xlsx;
                if (extension.Equals(".xls", StringComparison.OrdinalIgnoreCase))
                    format = SaveFormat.Excel97To2003;
                else if (extension.Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
                    format = SaveFormat.Xlsx;
                else if (extension.Equals(".xlsm", StringComparison.OrdinalIgnoreCase))
                    format = SaveFormat.Xlsm;

                // Save the encrypted workbook
                workbook.Save(outputPath, format);

                Console.WriteLine($"Encrypted workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
            }
        }
    }
}