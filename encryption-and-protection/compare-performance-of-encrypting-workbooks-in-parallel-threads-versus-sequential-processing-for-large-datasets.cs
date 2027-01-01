// Title: Measuring sequential vs parallel workbook encryption speed with Aspose.Cells in C# for large Excel files
// Common Searches: how to measure encryption time of large Excel workbooks using Aspose.Cells in C# | parallel workbook encryption with Aspose.Cells Parallel.For performance comparison | benchmark sequential and parallel Excel file encryption in .NET | C# code to encrypt multiple large .xlsx files concurrently with Aspose.Cells | compare Aspose.Cells encryption latency for sequential and multi‑threaded processing
// Tags: Aspose.Cells multi-threaded encryption | C# sequential workbook encryption timing | Aspose.Cells encryption benchmark | large Excel file encryption C# | Parallel.For encryption with Aspose.Cells | encryption performance measurement .NET

using System;
using System.Diagnostics;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;

// The sample creates a large template workbook, then encrypts several copies sequentially and again using Parallel.For, timing each approach with Stopwatch, and finally verifies that an encrypted file can be opened with the supplied password.
class Program
{
    static void Main()
    {
        // Number of workbooks to encrypt for the test
        const int workbookCount = 5;

        // Size of the generated workbook (large dataset)
        const int rows = 20000;
        const int columns = 50;

        // Password used for encryption
        const string password = "Secret123";

        // Directory to store generated and encrypted files
        string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "EncryptedWorkbooks");
        Directory.CreateDirectory(outputDir);

        // Create a template workbook that will be copied and encrypted
        string templatePath = Path.Combine(outputDir, "Template.xlsx");
        GenerateLargeWorkbook(templatePath, rows, columns);
        Console.WriteLine($"Template workbook created at: {templatePath}");

        // -------------------- Sequential Encryption --------------------
        Stopwatch swSequential = Stopwatch.StartNew();
        for (int i = 0; i < workbookCount; i++)
        {
            string destPath = Path.Combine(outputDir, $"Seq_Encrypted_{i}.xlsx");
            EncryptWorkbook(templatePath, destPath, password);
        }
        swSequential.Stop();
        Console.WriteLine($"Sequential encryption of {workbookCount} workbooks took {swSequential.ElapsedMilliseconds} ms");

        // -------------------- Parallel Encryption --------------------
        Stopwatch swParallel = Stopwatch.StartNew();
        Parallel.For(0, workbookCount, i =>
        {
            string destPath = Path.Combine(outputDir, $"Par_Encrypted_{i}.xlsx");
            EncryptWorkbook(templatePath, destPath, password);
        });
        swParallel.Stop();
        Console.WriteLine($"Parallel encryption of {workbookCount} workbooks took {swParallel.ElapsedMilliseconds} ms");

        // -------------------- Verification --------------------
        // Verify that one of the encrypted files can be opened with the password
        string verificationPath = Path.Combine(outputDir, $"Seq_Encrypted_0.xlsx");
        VerifyEncryptedWorkbook(verificationPath, password);
    }

    static void GenerateLargeWorkbook(string filePath, int rows, int columns)
    {
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                cells[r, c].PutValue($"R{r}C{c}");
            }
        }

        // Save without encryption
        workbook.Save(filePath, SaveFormat.Xlsx);
        workbook.Dispose();
    }

    /// <summary>
    /// Loads a workbook, applies password protection, and saves it.
    /// </summary>
    static void EncryptWorkbook(string sourcePath, string destinationPath, string password)
    {
        try
        {
            Workbook workbook = new Workbook(sourcePath);
            // Apply password for encryption
            workbook.Settings.Password = password;
            // Save encrypted workbook
            workbook.Save(destinationPath, SaveFormat.Xlsx);
            workbook.Dispose();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error encrypting '{sourcePath}' to '{destinationPath}': {ex.Message}");
        }
    }

    /// <summary>
    /// Attempts to open an encrypted workbook using the supplied password.
    /// </summary>
    static void VerifyEncryptedWorkbook(string encryptedPath, string password)
    {
        try
        {
            LoadOptions loadOptions = new LoadOptions { Password = password };
            Workbook workbook = new Workbook(encryptedPath, loadOptions);
            Console.WriteLine($"Verification succeeded for '{encryptedPath}'. First cell value: {workbook.Worksheets[0].Cells[0, 0].StringValue}");
            workbook.Dispose();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Verification failed for '{encryptedPath}': {ex.Message}");
        }
    }
}
