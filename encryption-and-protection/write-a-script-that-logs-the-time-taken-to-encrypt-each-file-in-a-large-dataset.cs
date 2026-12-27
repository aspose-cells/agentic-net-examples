using System;
using System.IO;
using System.Diagnostics;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Input folder containing Excel files (default if not provided)
        string inputFolder = args.Length > 0 ? args[0] : @"C:\Data\Input";
        // Output folder for encrypted files (default if not provided)
        string outputFolder = args.Length > 1 ? args[1] : @"C:\Data\Encrypted";

        // Ensure the output directory exists
        Directory.CreateDirectory(outputFolder);

        // Verify input directory exists
        if (!Directory.Exists(inputFolder))
        {
            Console.WriteLine($"Input folder does not exist: {inputFolder}");
            return;
        }

        // Password to apply to each workbook
        const string password = "SecretPassword";

        // Path for the log file
        string logFilePath = Path.Combine(outputFolder, "encryption_log.txt");

        try
        {
            using (StreamWriter logWriter = new StreamWriter(logFilePath, false))
            {
                // Iterate over all .xlsx files in the input directory
                foreach (string sourcePath in Directory.GetFiles(inputFolder, "*.xlsx"))
                {
                    string fileName = Path.GetFileName(sourcePath);
                    string destPath = Path.Combine(outputFolder, fileName);

                    try
                    {
                        // Start timing the encryption process for this file
                        Stopwatch sw = Stopwatch.StartNew();

                        // Load the workbook (ensure file exists)
                        if (!File.Exists(sourcePath))
                            throw new FileNotFoundException("Source file not found.", sourcePath);

                        Workbook workbook = new Workbook(sourcePath);

                        // Apply password protection (encryption)
                        workbook.Settings.Password = password;

                        // Save the encrypted workbook
                        workbook.Save(destPath, SaveFormat.Xlsx);

                        // Stop timing
                        sw.Stop();

                        // Log the result
                        string logEntry = $"{DateTime.UtcNow:u} - {fileName} encrypted in {sw.ElapsedMilliseconds} ms";
                        Console.WriteLine(logEntry);
                        logWriter.WriteLine(logEntry);
                    }
                    catch (Exception ex)
                    {
                        string errorEntry = $"{DateTime.UtcNow:u} - {fileName} FAILED: {ex.Message}";
                        Console.WriteLine(errorEntry);
                        logWriter.WriteLine(errorEntry);
                    }
                }
            }

            Console.WriteLine($"Encryption completed. Log saved to: {logFilePath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}