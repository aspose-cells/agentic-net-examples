// Title: Overwrite the original Excel workbook after adding a digital signature with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells save signed Excel file over the original without creating a backup | How to apply an X509Certificate2 digital signature to an Excel workbook and overwrite it using Aspose.Cells | Determine correct SaveFormat from file extension when overwriting a signed workbook in Aspose.Cells | Verify workbook.IsDigitallySigned before saving the signed file with Aspose.Cells in .NET
// Tags: overwrite signed workbook Aspose.Cells | digital signature X509Certificate2 Excel Aspose.Cells | determine SaveFormat from file extension Aspose.Cells | verify workbook.IsDigitallySigned C# | save workbook without backup Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsDigitalSignatureOverwrite
{
    // The example loads an Excel workbook and an X509 certificate, creates a DigitalSignature, adds it to the workbook, checks that the workbook is digitally signed, selects the appropriate SaveFormat based on the original file extension, and then overwrites the original file with the signed version, ensuring no backup is created if signing fails.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsDigitalSignatureOverwrite <WorkbookPath> <CertificatePath> <CertificatePassword> [SignatureComment]");
                return;
            }

            string workbookPath = args[0];
            string certPath = args[1];
            string certPassword = args[2];
            string signatureComment = args.Length >= 4 ? args[3] : "Signed by Aspose.Cells";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(certPath))
            {
                Console.WriteLine($"Error: Certificate file not found at '{certPath}'.");
                return;
            }

            try
            {
                // Load the workbook (auto-detect format)
                Workbook workbook = new Workbook(workbookPath);

                // Load the certificate
                X509Certificate2 certificate = new X509Certificate2(certPath, certPassword);

                // Create a digital signature instance
                DigitalSignature digitalSignature = new DigitalSignature(certificate, signatureComment, DateTime.Now);

                // Prepare a collection and add the signature
                DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                signatureCollection.Add(digitalSignature);

                // Apply the digital signature to the workbook
                workbook.AddDigitalSignature(signatureCollection);

                // Verify that the signature was added
                if (!workbook.IsDigitallySigned)
                {
                    Console.WriteLine("Error: The workbook reports that it is not digitally signed after AddDigitalSignature call.");
                    return;
                }

                // Determine the appropriate SaveFormat based on original file extension
                SaveFormat saveFormat = GetSaveFormatFromExtension(Path.GetExtension(workbookPath));

                // Overwrite the original file
                workbook.Save(workbookPath, saveFormat);
                Console.WriteLine($"Success: Workbook signed and overwritten at '{workbookPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during signing process: {ex.Message}");
                // No overwrite occurs because Save is only called after successful signing.
            }
        }

        /// <summary>
        /// Maps a file extension to the corresponding Aspose.Cells SaveFormat.
        /// Defaults to Xlsx if the extension is unrecognized.
        /// </summary>
        private static SaveFormat GetSaveFormatFromExtension(string extension)
        {
            if (string.IsNullOrWhiteSpace(extension))
                return SaveFormat.Xlsx;

            switch (extension.TrimStart('.').ToLowerInvariant())
            {
                case "xls":
                    return SaveFormat.Excel97To2003;
                case "xlsx":
                    return SaveFormat.Xlsx;
                case "xlsm":
                    return SaveFormat.Xlsm;
                case "xlsb":
                    return SaveFormat.Xlsb;
                case "csv":
                    return SaveFormat.Csv;
                case "ods":
                    return SaveFormat.ODS;
                case "pdf":
                    return SaveFormat.Pdf;
                default:
                    // Fallback to Xlsx for unknown extensions
                    return SaveFormat.Xlsx;
            }
        }
    }
}
