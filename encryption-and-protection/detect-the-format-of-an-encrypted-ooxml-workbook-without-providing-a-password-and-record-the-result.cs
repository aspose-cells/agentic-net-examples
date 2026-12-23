// Title: Detect whether an OOXML Excel workbook is encrypted without a password using Aspose.Cells FileFormatUtil in C#
// Common Searches: C# detect encrypted XLSX file without providing password using Aspose.Cells | How to check if an Excel workbook is password protected without opening it in .NET | Aspose.Cells FileFormatUtil detect encryption status of OOXML workbook programmatically | Determine file format and encryption flag of an Excel file in C# without loading the workbook | Get encryption flag of XLSM file using Aspose.Cells without supplying password
// Tags: Aspose.Cells FileFormatUtil DetectFileFormat | detect encrypted OOXML workbook C# | Excel encryption status without password | file format and encryption flag detection | write detection result to text file

using System;
using System.IO;
using Aspose.Cells;

namespace DetectEncryptedOoxmlWorkbook
{
    // A C# console utility that accepts a workbook path, verifies the file exists, and uses Aspose.Cells FileFormatUtil.DetectFileFormat to retrieve the FileFormatType and IsEncrypted flag without opening the workbook or providing a password. It reports the file name, full path, detected format, encryption status, and whether the format is OOXML (XLSX/XLSM/XLSB), prints the information to the console, and saves the same report to a DetectionResult.txt file in the source directory, handling errors gracefully.
    class Program
    {
        /// <param name="args">
        /// Expected single argument: full path to the workbook file to be examined.
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length != 1)
            {
                Console.WriteLine("Usage: DetectEncryptedOoxmlWorkbook <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - \"{workbookPath}\"");
                return;
            }

            try
            {
                // Use Aspose.Cells utility to detect file format without opening the workbook.
                // This works even if the file is password‑protected because it only inspects the
                // package structure and header bytes.
                FileFormatInfo formatInfo = FileFormatUtil.DetectFileFormat(workbookPath);

                // Build a human‑readable result string.
                string result = $"File: {Path.GetFileName(workbookPath)}{Environment.NewLine}" +
                                $"Full Path: {Path.GetFullPath(workbookPath)}{Environment.NewLine}" +
                                $"Detected Format: {formatInfo.FileFormatType}{Environment.NewLine}" +
                                $"Is Encrypted: {formatInfo.IsEncrypted}{Environment.NewLine}" +
                                $"Is OOXML (XLSX/XLSM/XLSB): {IsOoxml(formatInfo.FileFormatType)}";

                // Output to console.
                Console.WriteLine(result);

                // Record the result to a text file placed in the same directory as the input file.
                string resultFilePath = Path.Combine(Path.GetDirectoryName(workbookPath) ?? "", "DetectionResult.txt");
                File.WriteAllText(resultFilePath, result);
                Console.WriteLine($"Detection result written to: {resultFilePath}");
            }
            catch (Exception ex)
            {
                // Any unexpected exception (e.g., corrupted file) is reported.
                Console.WriteLine($"An error occurred while detecting the file format: {ex.Message}");
            }
        }

        /// <summary>
        /// Helper that determines whether a given FileFormatType belongs to the OOXML family.
        /// </summary>
        /// <param name="format">The FileFormatType reported by Aspose.Cells.</param>
        /// <returns>True if the format is XLSX, XLSM, or XLSB; otherwise false.</returns>
        private static bool IsOoxml(FileFormatType format)
        {
            return format == FileFormatType.Xlsx ||
                   format == FileFormatType.Xlsm ||
                   format == FileFormatType.Xlsb;
        }
    }
}
