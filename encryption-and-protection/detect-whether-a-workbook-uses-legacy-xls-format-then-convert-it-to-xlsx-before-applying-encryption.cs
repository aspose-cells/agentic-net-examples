// Title: Detect legacy XLS format, convert to XLSX, and encrypt with a password using Aspose.Cells for .NET
// Common Searches: how to detect an Excel 97‑2003 (XLS) workbook and convert it to XLSX before encryption with Aspose.Cells in C# | C# sample for converting legacy XLS files to modern XLSX and applying password protection using Aspose.Cells | programmatically check Workbook.FileFormat and set strong encryption options in Aspose.Cells | convert XLS to XLSX via MemoryStream then encrypt the file with a password in .NET
// Tags: detect Excel97To2003 format Workbook.FileFormat Aspose.Cells | convert legacy XLS to XLSX using MemoryStream Aspose.Cells | apply password protection strong encryption Aspose.Cells | save encrypted workbook as XLSX file Aspose.Cells | conditional format conversion before encryption C#

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLegacyToXlsxEncryption
{
    // The example loads an Excel file, uses Workbook.FileFormat to identify legacy XLS (Excel 97‑2003) workbooks, converts them to XLSX via a MemoryStream when needed, sets a password and strong encryption options, and saves the result as a new encrypted XLSX file with an "_encrypted" suffix.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect at least two arguments: input file path and password
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsLegacyToXlsxEncryption <input-file> <password>");
                return;
            }

            string inputPath = args[0];
            string password = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (Aspose.Cells automatically detects the format)
                Workbook workbook = new Workbook(inputPath);

                // Determine if the workbook is in legacy XLS format
                bool isLegacyXls = workbook.FileFormat == FileFormatType.Excel97To2003;

                if (isLegacyXls)
                {
                    Console.WriteLine("Detected legacy XLS format. Converting to XLSX before encryption...");

                    // Save the workbook to a memory stream in XLSX format
                    using (MemoryStream xlsxStream = new MemoryStream())
                    {
                        workbook.Save(xlsxStream, SaveFormat.Xlsx);
                        xlsxStream.Position = 0; // Reset stream position for reading

                        // Load the XLSX version back into a new Workbook instance
                        workbook = new Workbook(xlsxStream);
                    }
                }
                else
                {
                    Console.WriteLine("Workbook is already in XLSX (or other modern) format. Proceeding to encryption.");
                }

                // Apply password protection and encryption options
                workbook.Settings.Password = password;
                workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 128);

                // Prepare output path (same folder, suffix "_encrypted.xlsx")
                string outputDirectory = Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory();
                string outputFileName = Path.GetFileNameWithoutExtension(inputPath) + "_encrypted.xlsx";
                string outputPath = Path.Combine(outputDirectory, outputFileName);

                // Save the encrypted workbook as XLSX
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully encrypted and saved workbook to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
