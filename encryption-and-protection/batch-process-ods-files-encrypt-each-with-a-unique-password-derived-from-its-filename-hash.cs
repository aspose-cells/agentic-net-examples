// Title: Encrypt multiple ODS spreadsheets with per‑file SHA‑256 derived passwords using Aspose.Cells for .NET
// Common Searches: C# code to encrypt all .ods files in a folder with Aspose.Cells | How to generate a unique password from a spreadsheet filename for Aspose.Cells encryption | Batch protect ODS workbooks using SHA256 password derivation in .NET | Save encrypted ODS workbook with Aspose.Cells Settings.Password property | Automate ODS file encryption with per‑file passwords in C#
// Tags: batch ODS encryption Aspose.Cells | SHA256 filename password generation C# | Aspose.Cells workbook password protection | save encrypted ODS file .NET | automated spreadsheet security Aspose

using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using Aspose.Cells;

// The program receives a directory path, creates an "Encrypted" subfolder, iterates over each .ods file, derives a 16‑character password by hashing the file name with SHA‑256, assigns this password to Workbook.Settings.Password, and saves the workbook as a new encrypted .ods file with an "_encrypted" suffix.
class Program
{
    static void Main(string[] args)
    {
        // Determine the folder containing ODS files.
        string inputFolder;
        if (args.Length > 0 && Directory.Exists(args[0]))
        {
            inputFolder = args[0];
        }
        else
        {
            Console.WriteLine("Please provide a valid folder path containing ODS files as the first argument.");
            return;
        }

        // Create an output folder to store encrypted files.
        string outputFolder = Path.Combine(inputFolder, "Encrypted");
        Directory.CreateDirectory(outputFolder);

        // Get all ODS files in the input folder (non‑recursive).
        string[] odsFiles = Directory.GetFiles(inputFolder, "*.ods", SearchOption.TopDirectoryOnly);
        if (odsFiles.Length == 0)
        {
            Console.WriteLine("No ODS files found in the specified folder.");
            return;
        }

        foreach (string filePath in odsFiles)
        {
            try
            {
                string fileName = Path.GetFileName(filePath);
                string password = DerivePasswordFromFileName(fileName);

                Console.WriteLine($"Processing \"{fileName}\" with password \"{password}\"...");

                // Load the ODS workbook.
                Workbook workbook = new Workbook(filePath);

                // Set the encryption password.
                workbook.Settings.Password = password;

                // Build the output file name.
                string encryptedFileName = Path.GetFileNameWithoutExtension(fileName) + "_encrypted.ods";
                string encryptedPath = Path.Combine(outputFolder, encryptedFileName);

                // Save the workbook; the password set above will encrypt the file.
                workbook.Save(encryptedPath, SaveFormat.Ods);

                Console.WriteLine($"Encrypted file saved to \"{encryptedPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing \"{filePath}\": {ex.Message}");
            }
        }

        Console.WriteLine("Batch encryption completed.");
    }

    private static string DerivePasswordFromFileName(string fileName)
    {
        using (SHA256 sha256 = SHA256.Create())
        {
            byte[] hashBytes = sha256.ComputeHash(Encoding.UTF8.GetBytes(fileName));
            StringBuilder sb = new StringBuilder();
            foreach (byte b in hashBytes)
            {
                sb.Append(b.ToString("x2"));
            }
            // Use first 16 characters (8 bytes) to keep the password reasonably short.
            return sb.ToString().Substring(0, 16);
        }
    }
}
