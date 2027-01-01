// Title: Encrypt multiple Excel files in a folder with filename‑derived passwords using Aspose.Cells for .NET
// Common Searches: C# program to encrypt all Excel files in a directory with a password based on the file name | How to batch protect Excel workbooks using Aspose.Cells and SHA‑256 derived passwords | Encrypt .xlsx and .xls files automatically with unique passwords per file in .NET | Aspose.Cells encrypt workbook while preserving original format during folder processing | Generate a 16‑character password from a filename for Excel file encryption in C#
// Tags: batch Excel workbook encryption using Aspose.Cells | derive SHA‑256 password from filename in C# | set Workbook.Settings.Password for file protection | save encrypted workbook with SaveFormat.Auto to keep original type | traverse directory and encrypt supported Excel extensions | create encrypted output folder programmatically

using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using Aspose.Cells;

// The sample scans a given directory, derives a 16‑character password from each file name using the first eight bytes of a SHA‑256 hash, and encrypts every supported Excel file (xls, xlsx, xlsm, xlsb, ods, csv, tsv) with Aspose.Cells. Encrypted copies are saved in an "Encrypted" subfolder, preserving the original format via SaveFormat.Auto, while logging successes and failures.
class Program
{
    // Derive a 16‑character password from the file name (first 8 bytes of SHA‑256 hash)
    private static string DerivePassword(string fileName)
    {
        using (SHA256 sha256 = SHA256.Create())
        {
            byte[] hash = sha256.ComputeHash(Encoding.UTF8.GetBytes(fileName));
            var sb = new StringBuilder(16);
            for (int i = 0; i < 8; i++)
                sb.Append(hash[i].ToString("x2"));
            return sb.ToString();
        }
    }

    // Encrypt a workbook with the supplied password and save it preserving the original format
    private static void EncryptWorkbook(string sourcePath, string password, string destinationPath)
    {
        if (!File.Exists(sourcePath))
            throw new FileNotFoundException($"Source file not found: {sourcePath}");

        try
        {
            // Load the workbook (no password needed for reading)
            using (var workbook = new Workbook(sourcePath))
            {
                // Set the encryption password
                workbook.Settings.Password = password;

                // Save the encrypted workbook; SaveFormat.Auto determines format from extension
                workbook.Save(destinationPath, SaveFormat.Auto);
            }
        }
        catch (Exception ex)
        {
            // Wrap any exception to provide context
            throw new InvalidOperationException($"Failed to encrypt '{Path.GetFileName(sourcePath)}': {ex.Message}", ex);
        }
    }

    static void Main(string[] args)
    {
        // Validate input folder
        string folderPath;
        if (args.Length > 0 && Directory.Exists(args[0]))
        {
            folderPath = args[0];
        }
        else
        {
            Console.WriteLine("Please provide a valid folder path as the first argument.");
            return;
        }

        // Create output subfolder
        string outputFolder = Path.Combine(folderPath, "Encrypted");
        Directory.CreateDirectory(outputFolder);

        // Supported Excel extensions
        string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".ods", ".csv", ".tsv" };

        string[] files = Directory.GetFiles(folderPath, "*.*", SearchOption.TopDirectoryOnly);
        int processed = 0, failed = 0;

        foreach (string filePath in files)
        {
            string ext = Path.GetExtension(filePath);
            bool isSupported = Array.Exists(extensions, e => e.Equals(ext, StringComparison.OrdinalIgnoreCase));
            if (!isSupported)
                continue; // skip unsupported files

            try
            {
                string fileNameOnly = Path.GetFileNameWithoutExtension(filePath);
                string password = DerivePassword(fileNameOnly);
                string destPath = Path.Combine(outputFolder, Path.GetFileName(filePath));

                EncryptWorkbook(filePath, password, destPath);

                Console.WriteLine($"Encrypted '{Path.GetFileName(filePath)}' -> Password: {password}");
                processed++;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"ERROR processing '{Path.GetFileName(filePath)}': {ex.Message}");
                failed++;
            }
        }

        Console.WriteLine($"Batch encryption completed. Success: {processed}, Failed: {failed}");
    }
}
