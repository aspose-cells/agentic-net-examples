// Title: C# program to detect Excel file format, check encryption, and conditionally load workbook using Aspose.Cells
// Common Searches: how to use Aspose.Cells FileFormatUtil to detect encrypted Excel files in C# | load password protected Excel workbook after detecting file format with Aspose.Cells | prompt user for password only when Excel file is encrypted using Aspose.Cells | read non‑empty cells from an encrypted Excel file in .NET | determine if an Excel file is encrypted before opening with Aspose.Cells
// Tags: FileFormatUtil detect Excel encryption | LoadOptions password conditional loading | Aspose.Cells read non‑empty cells | C# command‑line Excel file validation | Workbook disposal best practice

using System;
using System.IO;
using Aspose.Cells;

namespace FileFormatAndEncryptionDemo
{
    // The console application validates command‑line arguments, checks that the input file exists, and uses Aspose.Cells.FileFormatUtil.DetectFileFormat to identify the Excel file format and its encryption status. If the file is encrypted, it obtains a password from the command line or prompts the user, then loads the workbook with LoadOptions.Password; otherwise it loads the workbook directly. It iterates through the first worksheet, printing each non‑empty cell's address and value, and finally disposes the Workbook instance.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Error: No input file specified.");
                Console.WriteLine("Usage: dotnet run -- <inputFilePath> [password]");
                return;
            }

            string inputPath = args[0];
            string suppliedPassword = args.Length >= 2 ? args[1] : null;

            // Ensure the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File \"{inputPath}\" does not exist.");
                return;
            }

            // Step 1: Detect file format and encryption status
            FileFormatInfo formatInfo;
            try
            {
                formatInfo = FileFormatUtil.DetectFileFormat(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to detect file format for \"{inputPath}\": {ex.Message}");
                return;
            }

            Console.WriteLine($"Detected file format: {formatInfo.FileFormatType}");
            Console.WriteLine($"Is encrypted: {formatInfo.IsEncrypted}");

            // Step 2: Determine password (if needed)
            string passwordToUse = null;
            if (formatInfo.IsEncrypted)
            {
                if (!string.IsNullOrEmpty(suppliedPassword))
                {
                    passwordToUse = suppliedPassword;
                }
                else
                {
                    Console.Write("The file is encrypted. Please enter the password: ");
                    passwordToUse = ReadPasswordFromConsole();
                }
            }

            // Step 3: Load the workbook (with or without password)
            Workbook workbook = null;
            try
            {
                if (formatInfo.IsEncrypted)
                {
                    var loadOptions = new LoadOptions { Password = passwordToUse };
                    workbook = new Workbook(inputPath, loadOptions);
                }
                else
                {
                    workbook = new Workbook(inputPath);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Step 4: Simple processing – print non‑empty cells of the first worksheet
            try
            {
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                Console.WriteLine($"\nProcessing worksheet: \"{sheet.Name}\"");
                foreach (Cell cell in cells)
                {
                    // A cell is considered non‑empty if its type is not Null
                    if (cell.Type != CellValueType.IsNull)
                    {
                        Console.WriteLine($"{cell.Name}: {cell.StringValue}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while processing workbook: {ex.Message}");
            }
            finally
            {
                workbook?.Dispose();
            }
        }

        private static string ReadPasswordFromConsole()
        {
            var pwd = string.Empty;
            ConsoleKeyInfo keyInfo;
            do
            {
                keyInfo = Console.ReadKey(intercept: true);
                if (keyInfo.Key == ConsoleKey.Enter)
                {
                    Console.WriteLine();
                    break;
                }
                if (keyInfo.Key == ConsoleKey.Backspace)
                {
                    if (pwd.Length > 0)
                    {
                        pwd = pwd[0..^1];
                        Console.Write("\b \b");
                    }
                }
                else
                {
                    pwd += keyInfo.KeyChar;
                    Console.Write("*");
                }
            } while (true);

            return pwd;
        }
    }
}
