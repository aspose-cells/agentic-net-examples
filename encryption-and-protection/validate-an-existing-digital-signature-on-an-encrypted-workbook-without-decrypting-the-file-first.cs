// Title: Validate digital signatures in a password‑protected XLSX workbook without decrypting it using Aspose.Cells for .NET
// Common Searches: how to read digital signatures from a password protected Excel file using Aspose.Cells C# | verify an encrypted XLSX workbook signature without providing a password in .NET | Aspose.Cells load encrypted workbook for signature validation only | C# get digital signature collection from a protected Excel workbook without decryption | check if digital signature is valid in an encrypted Excel file with Aspose.Cells
// Tags: digital signature validation encrypted XLSX Aspose.Cells | load workbook without password for signature verification .NET | Aspose.Cells digital signature collection enumeration | read OOXML digital signatures from protected Excel file | C# verify XAdES signature in password‑protected workbook

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

// The example loads a password‑protected XLSX file with LoadOptions that omit a password, accesses the workbook's DigitalSignatureCollection, enumerates each DigitalSignature, and outputs details such as Id, Comments, SignTime, IsValid, and XAdESType, allowing signature validation without decrypting the workbook.
class Program
{
    static void Main(string[] args)
    {
        // Expect the path to the encrypted workbook as the first argument.
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program.exe <encryptedWorkbookPath>");
            return;
        }

        string workbookPath = args[0];

        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: File not found - {workbookPath}");
            return;
        }

        try
        {
            // Load the workbook without providing a password.
            // The digital signature part of an OOXML package is not encrypted,
            // so Aspose.Cells can read it even if the workbook content is protected.
            var loadOptions = new LoadOptions(LoadFormat.Xlsx);
            // Do NOT set loadOptions.Password – we intentionally avoid decryption.

            var workbook = new Workbook(workbookPath, loadOptions);

            // Retrieve the collection of digital signatures attached to the workbook.
            DigitalSignatureCollection signatures = workbook.GetDigitalSignature();

            if (signatures == null)
            {
                Console.WriteLine("No digital signatures were found in the workbook.");
                return;
            }

            // Convert to a list to obtain the count (DigitalSignatureCollection does not expose Count directly).
            var signatureList = new List<DigitalSignature>();
            foreach (DigitalSignature sig in signatures)
            {
                signatureList.Add(sig);
            }

            if (signatureList.Count == 0)
            {
                Console.WriteLine("No digital signatures were found in the workbook.");
                return;
            }

            Console.WriteLine($"Digital signatures found: {signatureList.Count}");
            foreach (DigitalSignature signature in signatureList)
            {
                Console.WriteLine("--------------------------------------------------");
                Console.WriteLine($"Signature Id   : {signature.Id}");
                Console.WriteLine($"Comments       : {signature.Comments}");
                Console.WriteLine($"Signed On (UTC): {signature.SignTime:u}");
                Console.WriteLine($"Is Valid       : {signature.IsValid}");
                Console.WriteLine($"XAdES Type     : {signature.XAdESType}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook.");
            Console.WriteLine($"Message: {ex.Message}");
            Console.WriteLine($"StackTrace: {ex.StackTrace}");
        }
    }
}
