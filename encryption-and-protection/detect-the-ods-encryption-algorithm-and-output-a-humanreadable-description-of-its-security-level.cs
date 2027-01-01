// Title: Identify the encryption algorithm of an ODS file and evaluate its security strength using Aspose.Cells for .NET
// Common Searches: how to read ODS manifest.xml with C# to find encryption algorithm | Aspose.Cells detect encrypted ODS workbook and get algorithm name | determine security level of ODS encryption based on key size in .NET | C# program to extract ODS encryption details from META-INF/manifest.xml | check if ODS file is password protected using Aspose.Cells LoadOptions
// Tags: Aspose.Cells ODS encryption detection | C# extract ODS manifest encryption data | algorithm name to security level mapping | ODS file encrypted flag IsEncrypted check | AES key size security assessment in ODF

using System;
using System.IO;
using System.IO.Compression;
using System.Xml;
using Aspose.Cells;

// The example loads an ODS workbook with Aspose.Cells, checks the IsEncrypted flag, and when encrypted opens the ODS ZIP package to read META-INF/manifest.xml. It extracts the algorithm name and key size from the <manifest:algorithm> element, maps them to a security level (e.g., AES‑256 = strong), and prints the algorithm, key size, and assessed security strength.
class Program
{
    static void Main(string[] args)
    {
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <path-to-ods-file>");
            return;
        }

        string odsPath = args[0];

        if (!File.Exists(odsPath))
        {
            Console.WriteLine($"Error: File not found – \"{odsPath}\"");
            return;
        }

        try
        {
            // Attempt to load the ODS workbook without a password.
            var loadOptions = new LoadOptions(LoadFormat.Ods);
            Workbook wb = new Workbook(odsPath, loadOptions);

            // If the workbook loads, check the encryption flag.
            if (wb.Settings.IsEncrypted)
            {
                // Encrypted ODS – determine the algorithm.
                DetectAndReportOdsEncryption(odsPath);
            }
            else
            {
                Console.WriteLine("The ODS file is NOT encrypted.");
            }
        }
        catch (Exception ex)
        {
            // Loading failed – assume the file is password‑protected/encrypted.
            Console.WriteLine($"Unable to open the file without a password. Assuming it is encrypted. Details: {ex.Message}");
            DetectAndReportOdsEncryption(odsPath);
        }
    }

    private static void DetectAndReportOdsEncryption(string odsPath)
    {
        const string manifestPath = "META-INF/manifest.xml";

        try
        {
            using (ZipArchive archive = ZipFile.OpenRead(odsPath))
            {
                ZipArchiveEntry manifestEntry = archive.GetEntry(manifestPath);
                if (manifestEntry == null)
                {
                    Console.WriteLine("Manifest file not found inside the ODS package. Unable to determine encryption algorithm.");
                    return;
                }

                using (Stream manifestStream = manifestEntry.Open())
                {
                    XmlDocument doc = new XmlDocument();
                    doc.Load(manifestStream);

                    // Namespace used by ODF manifests
                    XmlNamespaceManager nsmgr = new XmlNamespaceManager(doc.NameTable);
                    nsmgr.AddNamespace("manifest", "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0");

                    // Look for <manifest:file-entry> elements that contain <manifest:encryption-data>
                    XmlNode encryptionNode = doc.SelectSingleNode("//manifest:file-entry/manifest:encryption-data/manifest:algorithm", nsmgr);
                    if (encryptionNode == null)
                    {
                        Console.WriteLine("No encryption algorithm information found in the manifest. The file may be encrypted with an unknown or custom method.");
                        return;
                    }

                    // The algorithm name is stored in the attribute manifest:algorithm-name
                    string algorithmName = encryptionNode.Attributes["manifest:algorithm-name"]?.Value ?? "Unknown";
                    string keySize = encryptionNode.Attributes["manifest:key-size"]?.Value ?? "Unknown";

                    string securityLevel = GetSecurityLevel(algorithmName, keySize);

                    Console.WriteLine($"Encryption algorithm detected: {algorithmName}");
                    Console.WriteLine($"Key size: {keySize} bits");
                    Console.WriteLine($"Security level: {securityLevel}");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to read encryption information: {ex.Message}");
        }
    }

    /// <summary>
    /// Maps known algorithm names and key sizes to a human‑readable security level.
    /// </summary>
    private static string GetSecurityLevel(string algorithmName, string keySize)
    {
        // Normalise the algorithm name for comparison
        string name = algorithmName.Trim().ToUpperInvariant();

        // Simple heuristic based on common ODF encryption algorithms
        if (name.Contains("AES"))
        {
            if (keySize == "256")
                return "Strong (AES‑256)";
            if (keySize == "128")
                return "Moderate (AES‑128)";
            return "Strong (AES)";
        }
        if (name.Contains("BLOWFISH"))
        {
            // Blowfish is considered weaker than modern AES
            return "Weak‑to‑Moderate (Blowfish)";
        }
        if (name.Contains("RC4"))
        {
            return "Weak (RC4 – deprecated)";
        }
        if (name.Contains("3DES") || name.Contains("TRIPLEDES"))
        {
            return "Moderate (3DES)";
        }

        // Fallback for unknown algorithms
        return "Unknown – cannot assess security level";
    }
}
