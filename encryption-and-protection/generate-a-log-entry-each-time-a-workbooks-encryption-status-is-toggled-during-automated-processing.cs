using System;
using System.IO;
using Aspose.Cells;

public class WorkbookEncryptionProcessor
{
    /// <summary>
    /// Toggles encryption on a workbook and logs the action.
    /// </summary>
    /// <param name="inputFilePath">Path to the source workbook.</param>
    /// <param name="outputFilePath">Path where the processed workbook will be saved.</param>
    /// <param name="password">Password to use for encryption/decryption.</param>
    /// <param name="logFilePath">Path to the log file.</param>
    public void ProcessWorkbook(string inputFilePath, string outputFilePath, string password, string logFilePath)
    {
        try
        {
            // Verify input file exists to avoid FileNotFoundException
            if (!File.Exists(inputFilePath))
                throw new FileNotFoundException("Input workbook not found.", inputFilePath);

            Workbook workbook;
            bool isEncrypted;

            // Attempt to load with the supplied password; if successful, the workbook was encrypted.
            try
            {
                var loadOptions = new LoadOptions(LoadFormat.Xlsx) { Password = password };
                workbook = new Workbook(inputFilePath, loadOptions);
                isEncrypted = true;
            }
            catch (CellsException)
            {
                // Loading failed – assume workbook is not encrypted and load normally.
                workbook = new Workbook(inputFilePath);
                isEncrypted = false;
            }

            // Toggle encryption status
            if (isEncrypted)
            {
                // Remove encryption
                workbook.Settings.Password = string.Empty;
            }
            else
            {
                // Apply encryption
                workbook.Settings.Password = password;
            }

            // Save the workbook to the specified output path
            workbook.Save(outputFilePath);

            // Prepare and append log entry
            string timeStamp = DateTime.UtcNow.ToString("o");
            string action = isEncrypted ? "Decrypted" : "Encrypted";
            string logEntry = $"{timeStamp} | {Path.GetFileName(inputFilePath)} -> {action} with password '{(isEncrypted ? "" : password)}'";
            File.AppendAllText(logFilePath, logEntry + Environment.NewLine);
        }
        catch (Exception ex)
        {
            // Log or rethrow as needed; for now we write to console for visibility.
            Console.Error.WriteLine($"Error processing workbook: {ex.Message}");
            throw;
        }
    }
}

public class Program
{
    public static void Main(string[] args)
    {
        // Example usage
        var processor = new WorkbookEncryptionProcessor();

        // Adjust paths as necessary
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";
        string password = "MySecretPwd";
        string logPath = "encryption_log.txt";

        try
        {
            processor.ProcessWorkbook(inputPath, outputPath, password, logPath);
            Console.WriteLine("Workbook processing completed successfully.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Processing failed: {ex.Message}");
        }
    }
}