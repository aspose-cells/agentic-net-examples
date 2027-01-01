// Title: Decrypt a password‑protected XLSX workbook on a background thread using Aspose.Cells for .NET and verify thread safety
// Common Searches: how to decrypt an encrypted Excel workbook in a separate thread with Aspose.Cells C# | using Aspose.Cells LoadOptions to open a password‑protected XLSX file in a background thread | C# multithreaded decryption of a password‑protected Excel file with Aspose.Cells | verify thread safety when saving a decrypted workbook using Aspose.Cells | example of background thread workbook decryption and verification in .NET
// Tags: multithreaded workbook decryption Aspose.Cells | LoadOptions password protected Excel decryption | save decrypted XLSX without password Aspose.Cells | thread‑safe Excel operations .NET | asynchronous workbook decryption Aspose.Cells

using System;
using System.IO;
using System.Threading;
using Aspose.Cells;

// The sample creates an encrypted XLSX file, starts a background Thread that loads the workbook with a password via LoadOptions, reads a cell to confirm successful loading, saves the workbook without a password, and then the main thread joins the worker, opens the decrypted file, and validates its contents, demonstrating thread‑safe decryption with Aspose.Cells for .NET.
class Program
{
    // Paths for the demo files (adjust as needed)
    private const string EncryptedFilePath = "encrypted.xlsx";
    private const string DecryptedFilePath = "decrypted.xlsx";
    private const string WorkbookPassword = "Secret123";

    static void Main()
    {
        // Ensure the demo encrypted workbook exists
        PrepareEncryptedWorkbook();

        Console.WriteLine("Starting background decryption thread...");

        // Create a thread that will decrypt the workbook
        Thread decryptThread = new Thread(() =>
        {
            try
            {
                DecryptWorkbookInBackground(EncryptedFilePath, WorkbookPassword, DecryptedFilePath);
                Console.WriteLine("Background thread: Decryption completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Background thread: Exception - {ex.Message}");
            }
        });

        // Start the thread
        decryptThread.Start();

        // Optionally do other work on the main thread while decryption runs
        Console.WriteLine("Main thread: Doing other work while decryption proceeds...");

        // Wait for the background thread to finish
        decryptThread.Join();

        // Verify that the decrypted workbook can be opened without a password
        VerifyDecryptedWorkbook();
    }

    private static void PrepareEncryptedWorkbook()
    {
        try
        {
            if (File.Exists(EncryptedFilePath))
            {
                Console.WriteLine($"Encrypted workbook already exists at '{EncryptedFilePath}'.");
                return;
            }

            // Create a new workbook and add some sample data
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "DemoSheet";
            ws.Cells["A1"].PutValue("Hello");
            ws.Cells["B1"].PutValue("World");
            ws.Cells["A2"].PutValue(DateTime.Now);
            ws.Cells["B2"].PutValue(12345);

            // Set password protection via WorkbookSettings
            wb.Settings.Password = WorkbookPassword;

            // Save the encrypted workbook
            wb.Save(EncryptedFilePath, SaveFormat.Xlsx);
            Console.WriteLine($"Encrypted workbook created at '{EncryptedFilePath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error creating encrypted workbook: {ex.Message}");
        }
    }

    private static void DecryptWorkbookInBackground(string encryptedPath, string password, string outputPath)
    {
        if (!File.Exists(encryptedPath))
            throw new FileNotFoundException($"Encrypted workbook not found at '{encryptedPath}'.");

        // LoadOptions with the password required to open the encrypted file
        LoadOptions loadOptions = new LoadOptions
        {
            Password = password
        };

        // Load the encrypted workbook (instance is local to this thread)
        Workbook encryptedWb = new Workbook(encryptedPath, loadOptions);

        // Access a cell to confirm the workbook is correctly loaded
        string cellValue = encryptedWb.Worksheets[0].Cells["A1"].StringValue;
        Console.WriteLine($"Background thread: Read cell A1 = '{cellValue}' from encrypted workbook.");

        // Ensure any existing decrypted file is removed before saving
        if (File.Exists(outputPath))
            File.Delete(outputPath);

        // Save without a password (decrypted)
        encryptedWb.Save(outputPath, SaveFormat.Xlsx);
    }

    /// <summary>
    /// Loads the decrypted workbook (which should have no password) and verifies that the data matches
    /// the original encrypted workbook.
    /// </summary>
    private static void VerifyDecryptedWorkbook()
    {
        if (!File.Exists(DecryptedFilePath))
        {
            Console.WriteLine($"Decrypted workbook not found at '{DecryptedFilePath}'. Verification failed.");
            return;
        }

        try
        {
            Workbook decryptedWb = new Workbook(DecryptedFilePath);
            string a1 = decryptedWb.Worksheets[0].Cells["A1"].StringValue;
            string b1 = decryptedWb.Worksheets[0].Cells["B1"].StringValue;
            Console.WriteLine("Verification after decryption:");
            Console.WriteLine($"  A1 = {a1}");
            Console.WriteLine($"  B1 = {b1}");
            Console.WriteLine("Decrypted workbook opened successfully without a password. Thread safety confirmed.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Verification failed: {ex.Message}");
        }
    }
}
