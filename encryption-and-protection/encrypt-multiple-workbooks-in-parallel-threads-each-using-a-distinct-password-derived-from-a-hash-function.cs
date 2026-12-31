using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Security.Cryptography;
using Aspose.Cells;

namespace WorkbookEncryptionParallel
{
    class Program
    {
        // Secret used to diversify passwords (could be any string, keep it safe)
        private const string SecretKey = "MySuperSecretKey123!";

        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorkbookEncryptionParallel <inputFolder> <outputFolder>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create output folder: {ex.Message}");
                    return;
                }
            }

            // Get all workbook files (support common Excel extensions)
            var workbookFiles = Directory.EnumerateFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly)
                                        .Where(f => f.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) ||
                                                    f.EndsWith(".xls", StringComparison.OrdinalIgnoreCase) ||
                                                    f.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase) ||
                                                    f.EndsWith(".ods", StringComparison.OrdinalIgnoreCase))
                                        .ToList();

            if (!workbookFiles.Any())
            {
                Console.WriteLine("No workbook files found in the input folder.");
                return;
            }

            Console.WriteLine($"Found {workbookFiles.Count} workbook(s). Starting encryption...");

            // Process each workbook in parallel
            ParallelOptions parallelOptions = new ParallelOptions
            {
                // Adjust degree of parallelism as needed; default uses environment processor count
                MaxDegreeOfParallelism = Environment.ProcessorCount
            };

            Parallel.ForEach(workbookFiles, parallelOptions, workbookPath =>
            {
                try
                {
                    // Load the workbook (no password needed for unprotected files)
                    var loadOptions = new LoadOptions(); // default options
                    Workbook workbook = new Workbook(workbookPath, loadOptions);

                    // Derive a unique password for this workbook
                    string password = DerivePassword(Path.GetFileName(workbookPath));

                    // Set the password on the workbook settings
                    workbook.Settings.Password = password;

                    // Determine output file path
                    string outputFilePath = Path.Combine(outputFolder, Path.GetFileName(workbookPath));

                    // Save the encrypted workbook (same format as original)
                    SaveFormat format = GetSaveFormatFromExtension(outputFilePath);
                    workbook.Save(outputFilePath, format);

                    Console.WriteLine($"[Thread {Task.CurrentId}] Encrypted '{Path.GetFileName(workbookPath)}' with password '{password}'. Saved to '{outputFilePath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[Thread {Task.CurrentId}] Error processing '{Path.GetFileName(workbookPath)}': {ex.Message}");
                }
            });

            Console.WriteLine("Encryption process completed.");
        }

        /// <summary>
        /// Derives a password from the file name using SHA256 and a secret key.
        /// The resulting password is the first 16 characters of the hex string.
        /// </summary>
        private static string DerivePassword(string fileName)
        {
            using (SHA256 sha256 = SHA256.Create())
            {
                string combined = SecretKey + fileName;
                byte[] hashBytes = sha256.ComputeHash(Encoding.UTF8.GetBytes(combined));
                // Convert to hex string
                string hex = BitConverter.ToString(hashBytes).Replace("-", "").ToLowerInvariant();
                // Use first 16 characters (8 bytes) as password – adjust length as needed
                return hex.Substring(0, 16);
            }
        }

        /// <summary>
        /// Maps a file extension to the corresponding Aspose.Cells SaveFormat.
        /// </summary>
        private static SaveFormat GetSaveFormatFromExtension(string filePath)
        {
            string ext = Path.GetExtension(filePath).ToLowerInvariant();
            return ext switch
            {
                ".xlsx" => SaveFormat.Xlsx,
                ".xls" => SaveFormat.Excel97To2003,
                ".xlsm" => SaveFormat.Xlsm,
                ".ods" => SaveFormat.ODS,
                _ => SaveFormat.Xlsx // fallback
            };
        }
    }
}