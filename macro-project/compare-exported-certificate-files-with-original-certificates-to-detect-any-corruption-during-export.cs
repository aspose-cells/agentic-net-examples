// Title: Check VBA macro signing certificate integrity by comparing exported CertRawData with the original .cer file using Aspose.Cells for .NET
// Common Searches: how to verify that a VBA project certificate exported by Aspose.Cells matches the original .cer file in C# | detect corruption in exported VBA macro certificate using Aspose.Cells VbaProject | compare CertRawData byte array from Excel VBA project with external certificate in .NET | Aspose.Cells C# code to validate VBA macro signing certificate after export | retrieve and compare VBA project certificate bytes with original certificate file
// Tags: VbaProject CertRawData comparison C# | exported VBA certificate integrity Aspose.Cells | certificate byte array mismatch detection | validate VBA macro signing certificate .NET | Aspose.Cells VBA project certificate verification

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;
using System.Security.Cryptography.X509Certificates;

namespace CertificateExportVerification
{
    // The example loads an Excel workbook with Aspose.Cells, accesses its VBA project, ensures the project is signed, extracts the certificate raw data via VbaProject.CertRawData, reads the original .cer file bytes, compares the two byte arrays for exact equality, reports success or the first mismatching byte index, and optionally writes the exported certificate to a file for manual inspection.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: CertificateExportVerification <WorkbookPath> <OriginalCertificatePath>");
                    return;
                }

                string workbookPath = args[0];
                string originalCertPath = args[1];

                // Verify that the files exist
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                    return;
                }

                if (!File.Exists(originalCertPath))
                {
                    Console.WriteLine($"Error: Original certificate file not found at '{originalCertPath}'.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                VbaProject vbaProject = workbook.VbaProject;

                // Ensure the workbook actually contains a VBA project
                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Check if the VBA project is signed
                if (!vbaProject.IsSigned)
                {
                    Console.WriteLine("The VBA project in the workbook is not signed. No certificate data to compare.");
                    return;
                }

                // Retrieve the exported certificate raw data from the VBA project
                byte[] exportedCertData = vbaProject.CertRawData;
                if (exportedCertData == null || exportedCertData.Length == 0)
                {
                    Console.WriteLine("Failed to retrieve certificate raw data from the VBA project.");
                    return;
                }

                // Load the original certificate file bytes
                byte[] originalCertData = File.ReadAllBytes(originalCertPath);
                if (originalCertData == null || originalCertData.Length == 0)
                {
                    Console.WriteLine("Failed to read the original certificate file or it is empty.");
                    return;
                }

                // Compare the two byte arrays
                bool areEqual = CompareByteArrays(exportedCertData, originalCertData, out int mismatchIndex);

                // Output the comparison result
                if (areEqual)
                {
                    Console.WriteLine("SUCCESS: Exported certificate matches the original certificate. No corruption detected.");
                }
                else
                {
                    Console.WriteLine($"FAILURE: Certificate data differs. First mismatch at byte index {mismatchIndex}.");
                    Console.WriteLine($"Exported length: {exportedCertData.Length} bytes, Original length: {originalCertData.Length} bytes.");
                }

                // Optional: write the exported certificate to a file for manual inspection
                string exportedPath = Path.Combine(Path.GetDirectoryName(workbookPath) ?? ".", "ExportedCertificate.cer");
                File.WriteAllBytes(exportedPath, exportedCertData);
                Console.WriteLine($"Exported certificate data saved to '{exportedPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Compares two byte arrays for equality.
        /// </summary>
        /// <param name="first">First byte array.</param>
        /// <param name="second">Second byte array.</param>
        /// <param name="mismatchIndex">If arrays differ, the index of the first mismatching byte; otherwise -1.</param>
        /// <returns>True if arrays are identical in length and content; otherwise false.</returns>
        private static bool CompareByteArrays(byte[] first, byte[] second, out int mismatchIndex)
        {
            mismatchIndex = -1;

            if (first == null || second == null)
                return false;

            if (first.Length != second.Length)
                return false;

            for (int i = 0; i < first.Length; i++)
            {
                if (first[i] != second[i])
                {
                    mismatchIndex = i;
                    return false;
                }
            }

            return true;
        }
    }
}
