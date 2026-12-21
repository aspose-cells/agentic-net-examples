// Title: Detect Excel 97‑2003 (XLS) files and encrypt them with a password using Aspose.Cells for .NET
// Common Searches: how to check if an Excel file is XLS format with Aspose.Cells in C# | apply password protection to a legacy XLS workbook using Aspose.Cells .NET | encrypt an Excel 97‑2003 file programmatically with Aspose.Cells C# | use FileFormatUtil to identify Excel97To2003 and save encrypted XLS in C# | set Workbook.Settings.Password and XlsSaveOptions to protect binary Excel files
// Tags: detect Excel97To2003 format Aspose.Cells | password protect legacy XLS using XlsSaveOptions | encrypt binary Excel workbook C# Aspose.Cells | FileFormatUtil file type detection .NET | Workbook.Settings.Password encryption

using System;
using Aspose.Cells;

// The example program takes an Excel file path and a password, uses Aspose.Cells FileFormatUtil to determine whether the file is an Excel 97‑2003 (XLS) workbook, and if so loads it, assigns the password via Workbook.Settings, configures XlsSaveOptions (including document property encryption), and saves an encrypted XLS copy. Non‑XLS files are reported and left unchanged.
class Program
{
    static void Main(string[] args)
    {
        // Expect two arguments: the path to the Excel file and the password to apply.
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputFilePath> <password>");
            return;
        }

        string inputPath = args[0];
        string password = args[1];

        try
        {
            // -----------------------------------------------------------------
            // 1. Detect the file format using Aspose.Cells utility.
            // -----------------------------------------------------------------
            FileFormatInfo formatInfo = FileFormatUtil.DetectFileFormat(inputPath);
            Console.WriteLine($"Detected format: {formatInfo.FileFormatType}");

            // -----------------------------------------------------------------
            // 2. If the file is a legacy binary XLS, apply encryption.
            // -----------------------------------------------------------------
            if (formatInfo.FileFormatType == FileFormatType.Excel97To2003)
            {
                // Load the workbook (no password needed for reading because it is unprotected).
                Workbook workbook = new Workbook(inputPath);

                // Set the password that will be required to open the file.
                // This triggers Aspose.Cells to encrypt the workbook when it is saved.
                workbook.Settings.Password = password;

                // Create XlsSaveOptions – this class is specific to the XLS format.
                XlsSaveOptions saveOptions = new XlsSaveOptions();

                // Optional: ensure document properties are also encrypted (default is true).
                saveOptions.EncryptDocumentProperties = true;

                // Build an output file name.
                string outputPath = System.IO.Path.Combine(
                    System.IO.Path.GetDirectoryName(inputPath) ?? string.Empty,
                    System.IO.Path.GetFileNameWithoutExtension(inputPath) + "_encrypted.xls");

                // Save the workbook with the encryption options.
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Encrypted XLS file saved to: {outputPath}");
            }
            else
            {
                Console.WriteLine("The supplied file is not a legacy XLS (Excel 97‑2003) workbook.");
                Console.WriteLine("No encryption was applied.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
