using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

class Program
{
    /// <summary>
    /// Entry point. Arguments:
    ///   0 - Input directory containing encrypted Excel files (XLSX)
    ///   1 - Output directory where sanitized, re‑encrypted files will be saved
    ///   2 - Current password used for all input files (same password assumed)
    ///   3 - New password to apply to all output files
    /// </summary>
    static void Main(string[] args)
    {
        if (args.Length != 4)
        {
            Console.WriteLine("Usage: Program <inputDir> <outputDir> <oldPassword> <newPassword>");
            return;
        }

        string inputDir = args[0];
        string outputDir = args[1];
        string oldPassword = args[2];
        string newPassword = args[3];

        if (!Directory.Exists(inputDir))
        {
            Console.WriteLine($"Error: Input directory \"{inputDir}\" does not exist.");
            return;
        }

        if (!Directory.Exists(outputDir))
        {
            try
            {
                Directory.CreateDirectory(outputDir);
                Console.WriteLine($"Created output directory \"{outputDir}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create output directory \"{outputDir}\": {ex.Message}");
                return;
            }
        }

        string[] files = Directory.GetFiles(inputDir, "*.xlsx", SearchOption.TopDirectoryOnly);
        if (files.Length == 0)
        {
            Console.WriteLine($"No .xlsx files found in \"{inputDir}\".");
            return;
        }

        foreach (string filePath in files)
        {
            string fileName = Path.GetFileName(filePath);
            Console.WriteLine($"Processing \"{fileName}\"...");

            try
            {
                // Ensure the file exists before attempting to load it.
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found: \"{filePath}\". Skipping.");
                    continue;
                }

                // Load the workbook using the old password.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = oldPassword
                };

                Workbook workbook = new Workbook(filePath, loadOptions);

                // ----------- Data Sanitization -----------
                // Example rule: replace any cell containing the word "CONFIDENTIAL"
                // with "[REDACTED]" and replace formulas with their evaluated values.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Skip empty cells
                            if (cell == null || cell.Type == CellValueType.IsNull)
                                continue;

                            // Replace formulas with their calculated values
                            if (cell.IsFormula)
                            {
                                workbook.CalculateFormula();
                                object value = cell.Value;
                                cell.PutValue(value);
                            }

                            // Redact confidential strings
                            if (cell.Type == CellValueType.IsString)
                            {
                                string text = cell.StringValue;
                                if (!string.IsNullOrEmpty(text) &&
                                    text.IndexOf("CONFIDENTIAL", StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    cell.PutValue("[REDACTED]");
                                }
                            }
                        }
                    }
                }

                // ----------- Re‑encrypt with new password -----------
                // Set the workbook password before saving.
                workbook.Settings.Password = newPassword;

                // Use default save options for XLSX.
                OoxmlSaveOptions saveOptions = new OoxmlSaveOptions(SaveFormat.Xlsx);

                string outputPath = Path.Combine(outputDir, fileName);
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Successfully saved sanitized file to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to process \"{fileName}\": {ex.Message}");
                // Continue with next file instead of aborting the whole batch.
            }
        }

        Console.WriteLine("Batch processing completed.");
    }
}