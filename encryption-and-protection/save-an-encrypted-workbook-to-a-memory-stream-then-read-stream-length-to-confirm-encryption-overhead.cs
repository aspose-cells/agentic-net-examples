// Title: Encrypt an Excel workbook, save it to a MemoryStream, and measure the size overhead with Aspose.Cells for .NET
// Common Searches: how to encrypt an Excel workbook and write it to a MemoryStream using Aspose.Cells C# | determine the size increase caused by password protection in an XLSX file with Aspose.Cells | load a password‑protected workbook from a MemoryStream in .NET using Aspose.Cells | compare encrypted and unencrypted workbook stream lengths in C# code | verify that a workbook saved to a MemoryStream is encrypted with Aspose.Cells
// Tags: encrypt workbook to MemoryStream using Aspose.Cells | calculate encrypted XLSX size difference in .NET | load password protected workbook from MemoryStream Aspose.Cells | Workbook.Settings.Password encryption example | compare encrypted vs unencrypted workbook stream length

using System;
using System.IO;
using Aspose.Cells;

// The example creates a simple workbook, saves it unencrypted to a MemoryStream, applies a password via Workbook.Settings.Password, saves the encrypted workbook to another MemoryStream, reloads it with LoadOptions to confirm encryption, and computes the byte‑level overhead introduced by the encryption.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a simple workbook and add some data
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue("Hello, encrypted world!");
            sheet.Cells["A2"].PutValue(DateTime.Now);

            // ------------------------------------------------------------
            // 2. Save the workbook without encryption to a memory stream
            // ------------------------------------------------------------
            long unencryptedSize;
            using (MemoryStream unencryptedStream = new MemoryStream())
            {
                workbook.Save(unencryptedStream, SaveFormat.Xlsx);
                unencryptedSize = unencryptedStream.Length;
                Console.WriteLine($"Unencrypted workbook size: {unencryptedSize} bytes");
            }

            // ------------------------------------------------------------
            // 3. Apply password protection (encryption)
            // ------------------------------------------------------------
            workbook.Settings.Password = "Secret123";

            // ------------------------------------------------------------
            // 4. Save the encrypted workbook to a new memory stream
            // ------------------------------------------------------------
            long encryptedSize;
            using (MemoryStream encryptedStream = new MemoryStream())
            {
                workbook.Save(encryptedStream, SaveFormat.Xlsx);
                encryptedSize = encryptedStream.Length;
                Console.WriteLine($"Encrypted workbook size: {encryptedSize} bytes");

                // --------------------------------------------------------
                // 5. Verify that the saved file is indeed encrypted
                // --------------------------------------------------------
                encryptedStream.Position = 0; // reset for reading
                LoadOptions loadOptions = new LoadOptions { Password = "Secret123" };
                Workbook loadedEncrypted = new Workbook(encryptedStream, loadOptions);
                Console.WriteLine($"Loaded encrypted workbook IsEncrypted: {loadedEncrypted.Settings.IsEncrypted}");
            }

            // ------------------------------------------------------------
            // 6. Show the encryption overhead (if any)
            // ------------------------------------------------------------
            long overhead = encryptedSize - unencryptedSize;
            Console.WriteLine($"Encryption overhead: {overhead} bytes");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
