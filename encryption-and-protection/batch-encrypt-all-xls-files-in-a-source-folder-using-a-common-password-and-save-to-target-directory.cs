// Title: Encrypt multiple XLS and XLT files in a folder with a password using Aspose.Cells for .NET (C#)
// Common Searches: C# program to apply password protection to all .xls files in a directory with Aspose.Cells | How to batch encrypt Excel 97‑2003 workbooks using Aspose.Cells in .NET | Set 128‑bit encryption for a collection of XLS/XLT files with Aspose.Cells C# | Command‑line tool for encrypting multiple Excel files with a shared password | Aspose.Cells encrypt multiple workbooks and save to another folder C#
// Tags: batch encrypt XLS workbooks Aspose.Cells | password protect Excel 97‑2003 files C# | strong 128‑bit encryption Aspose.Cells workbook | save encrypted workbook Excel97To2003 format | process directory of Excel files C#

using System;
using System.IO;
using Aspose.Cells;

namespace BatchEncryptXls
{
    // A console application that takes a source folder, a target folder, and a password, then iterates over all .xls and .xlt files in the source directory, loads each workbook with Aspose.Cells, applies the supplied password, enables 128‑bit strong encryption, and saves the encrypted copy to the target folder in Excel 97‑2003 format, while reporting progress and handling errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect three arguments: source folder, target folder, password
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: BatchEncryptXls <sourceFolder> <targetFolder> <password>");
                return;
            }

            string sourceFolder = args[0];
            string targetFolder = args[1];
            string password = args[2];

            if (!Directory.Exists(sourceFolder))
            {
                Console.WriteLine($"Error: Source folder does not exist: {sourceFolder}");
                return;
            }

            // Ensure target folder exists
            Directory.CreateDirectory(targetFolder);

            // Get all .xls files (including .xls and .xlt) in the source folder (non‑recursive)
            string[] files = Directory.GetFiles(sourceFolder, "*.xls", SearchOption.TopDirectoryOnly);
            string[] templateFiles = Directory.GetFiles(sourceFolder, "*.xlt", SearchOption.TopDirectoryOnly);
            string[] allFiles = new string[files.Length + templateFiles.Length];
            files.CopyTo(allFiles, 0);
            templateFiles.CopyTo(allFiles, files.Length);

            if (allFiles.Length == 0)
            {
                Console.WriteLine("No XLS/XLT files found in the source folder.");
                return;
            }

            Console.WriteLine($"Found {allFiles.Length} file(s) to encrypt.");

            foreach (string sourcePath in allFiles)
            {
                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(sourcePath);

                    // Set the password that will be required to open the file
                    workbook.Settings.Password = password;

                    // Optional: set stronger encryption (128‑bit)
                    workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 128);

                    // Determine the output file name
                    string fileName = Path.GetFileName(sourcePath);
                    string targetPath = Path.Combine(targetFolder, fileName);

                    // Save using the Excel 97‑2003 format
                    workbook.Save(targetPath, SaveFormat.Excel97To2003);

                    Console.WriteLine($"Encrypted and saved: {fileName}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process '{Path.GetFileName(sourcePath)}': {ex.Message}");
                }
            }

            Console.WriteLine("Batch encryption completed.");
        }
    }
}
