// Title: Determine Excel workbook encryption algorithm and assess its strength using Aspose.Cells for .NET
// Common Searches: how to get the encryption algorithm of a password-protected Excel file with Aspose.Cells C# | C# code to check if an Excel workbook uses strong encryption (AES) via Aspose.Cells | retrieve workbook.Settings.EncryptionAlgorithm value when property is unavailable in Aspose.Cells | detect weak encryption such as RC4 or DES in an encrypted .xlsx using Aspose.Cells | programmatically evaluate Excel file encryption strength with Aspose.Cells .NET
// Tags: Aspose.Cells workbook encryption detection | C# evaluate Excel encryption strength | reflection fallback EncryptionAlgorithm property | strong encryption algorithms AES256 Aspose.Cells | weak encryption algorithms RC4 DES Aspose.Cells

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace WorkbookEncryptionInspector
{
    // Loads an Excel workbook with Aspose.Cells, checks if it is encrypted, obtains the encryption algorithm via the Settings.EncryptionAlgorithm property or a reflection fallback, compares the algorithm against a list of strong algorithms, and logs whether the workbook's encryption is strong or weak.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook – can be passed as a command‑line argument.
            string workbookPath = args.Length > 0 ? args[0] : "sample.xlsx";

            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found – {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook (Aspose.Cells automatically detects encryption).
                Workbook workbook = new Workbook(workbookPath);

                // Check whether the workbook is encrypted.
                bool isEncrypted = workbook.Settings.IsEncrypted;
                Console.WriteLine($"Workbook \"{workbookPath}\" encrypted: {isEncrypted}");

                if (!isEncrypted)
                {
                    Console.WriteLine("No encryption algorithm to evaluate.");
                    return;
                }

                // Try to obtain the encryption algorithm via the strongly‑typed property.
                // If the property does not exist in the current version, fall back to reflection.
                string algorithmName = GetEncryptionAlgorithmName(workbook);

                if (string.IsNullOrEmpty(algorithmName))
                {
                    Console.WriteLine("Unable to determine the encryption algorithm.");
                    return;
                }

                Console.WriteLine($"Encryption algorithm: {algorithmName}");

                // Determine strength.
                bool isStrong = IsStrongAlgorithm(algorithmName);
                Console.WriteLine($"Encryption strength: {(isStrong ? "Strong" : "Weak")}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Exception while processing workbook: {ex.Message}");
            }
        }

        private static string GetEncryptionAlgorithmName(Workbook workbook)
        {
            // Preferred: direct property (available in recent Aspose.Cells versions).
            // The property is called EncryptionAlgorithm and returns an enum.
            try
            {
                // Direct access – compile‑time safe if the property exists.
                // Uncomment the line below if your version exposes it:
                // return workbook.Settings.EncryptionAlgorithm.ToString();
            }
            catch
            {
                // Ignored – will try reflection next.
            }

            // Reflection fallback.
            var settingsType = workbook.Settings.GetType();
            var algoProp = settingsType.GetProperty("EncryptionAlgorithm");
            if (algoProp != null)
            {
                object algoValue = algoProp.GetValue(workbook.Settings);
                return algoValue?.ToString() ?? string.Empty;
            }

            // Some older versions expose the algorithm via LoadOptions after loading.
            // Attempt to retrieve it from the workbook's internal LoadOptions if present.
            var loadOptionsProp = settingsType.GetProperty("LoadOptions");
            if (loadOptionsProp != null)
            {
                var loadOptions = loadOptionsProp.GetValue(workbook.Settings);
                if (loadOptions != null)
                {
                    var loType = loadOptions.GetType();
                    var algoProp2 = loType.GetProperty("EncryptionAlgorithm");
                    if (algoProp2 != null)
                    {
                        object algoValue2 = algoProp2.GetValue(loadOptions);
                        return algoValue2?.ToString() ?? string.Empty;
                    }
                }
            }

            return string.Empty;
        }

        /// <summary>
        /// Determines whether the given algorithm name is considered strong.
        /// </summary>
        private static bool IsStrongAlgorithm(string algorithmName)
        {
            // Normalise for case‑insensitive comparison.
            string name = algorithmName.Trim().ToUpperInvariant();

            // List of algorithms Aspose.Cells reports (examples):
            // AES128, AES256, AES, RC4, XOR, DES, DESX, MD5, SHA1, SHA256, SHA512, etc.
            // Strong: AES (128/256), SHA256/512, etc.
            // Weak: RC4, XOR, DES, MD5, SHA1, etc.

            var strongAlgorithms = new HashSet<string>
            {
                "AES128",
                "AES256",
                "AES",
                "SHA256",
                "SHA512",
                "3DES",
                "TRIPLEDES"
            };

            // If the name contains any strong identifier, treat as strong.
            foreach (var strong in strongAlgorithms)
            {
                if (name.Contains(strong))
                    return true;
            }

            // Anything else is considered weak for this simple check.
            return false;
        }
    }
}
