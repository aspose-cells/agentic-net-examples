using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace BatchDecryptMaskEncrypt
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   1. Input folder containing encrypted Excel files.
        ///   2. Output folder where re‑encrypted files will be saved.
        ///   3. Old password used to decrypt the source files.
        ///   4. New password to protect the output files.
        ///   5. Column letters that contain sensitive data (e.g. "B,D,F").
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 5)
            {
                Console.WriteLine("Usage: BatchDecryptMaskEncrypt <inputFolder> <outputFolder> <oldPassword> <newPassword> <sensitiveColumns>");
                Console.WriteLine("Example: BatchDecryptMaskEncrypt \"C:\\Input\" \"C:\\Output\" \"oldPass\" \"newPass\" \"B,D,F\"");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];
            string oldPassword = args[2];
            string newPassword = args[3];
            string[] columnLetters = args[4].Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder does not exist: {inputFolder}");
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
                    Console.WriteLine($"Error: Could not create output folder: {outputFolder}. Exception: {ex.Message}");
                    return;
                }
            }

            // Convert column letters to zero‑based indices
            List<int> sensitiveColumnIndices = new List<int>();
            foreach (var letter in columnLetters)
            {
                int index = ColumnLetterToIndex(letter.Trim().ToUpperInvariant());
                if (index >= 0)
                {
                    sensitiveColumnIndices.Add(index);
                }
                else
                {
                    Console.WriteLine($"Warning: Invalid column letter '{letter}'. It will be ignored.");
                }
            }

            if (sensitiveColumnIndices.Count == 0)
            {
                Console.WriteLine("Error: No valid sensitive columns were provided.");
                return;
            }

            string[] files = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (files.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in {inputFolder}");
                return;
            }

            foreach (var filePath in files)
            {
                string fileName = Path.GetFileName(filePath);
                Console.WriteLine($"Processing file: {fileName}");

                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Skipped: File not found - {filePath}");
                    continue;
                }

                try
                {
                    // Load the workbook with the old password
                    LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                    {
                        Password = oldPassword
                    };
                    Workbook workbook = new Workbook(filePath, loadOptions);

                    // Apply data masking on each worksheet
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        MaskSensitiveColumns(sheet, sensitiveColumnIndices);
                    }

                    // Set new write‑protection password
                    workbook.Settings.WriteProtection.Password = newPassword;

                    // Save the masked and re‑encrypted workbook
                    string outputPath = Path.Combine(outputFolder, fileName);
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Successfully saved masked and re‑encrypted file to: {outputPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process '{fileName}'. Exception: {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }

        /// <summary>
        /// Masks the data in the specified columns of a worksheet.
        /// String values become "*****", numeric values become 0, dates become 1/1/1900,
        /// and all other types are cleared.
        /// </summary>
        private static void MaskSensitiveColumns(Worksheet worksheet, List<int> columnIndices)
        {
            Cells cells = worksheet.Cells;
            int maxRow = cells.MaxDataRow;

            foreach (int colIndex in columnIndices)
            {
                for (int row = 0; row <= maxRow; row++)
                {
                    Cell cell = cells[row, colIndex];
                    if (cell == null) continue;

                    switch (cell.Type)
                    {
                        case CellValueType.IsString:
                            cell.PutValue("*****");
                            break;
                        case CellValueType.IsNumeric:
                            cell.PutValue(0);
                            break;
                        case CellValueType.IsDateTime:
                            // Set to a neutral date (e.g., 1900‑01‑01)
                            cell.PutValue(new DateTime(1900, 1, 1));
                            break;
                        case CellValueType.IsBool:
                            cell.PutValue(false);
                            break;
                        case CellValueType.IsError:
                        case CellValueType.IsNull:
                        default:
                            cell.PutValue(string.Empty);
                            break;
                    }
                }
            }
        }

        /// <summary>
        /// Converts an Excel column letter (e.g., "A", "AB") to a zero‑based column index.
        /// Returns -1 if the input is not a valid column letter.
        /// </summary>
        private static int ColumnLetterToIndex(string columnLetter)
        {
            if (string.IsNullOrEmpty(columnLetter))
                return -1;

            int index = 0;
            foreach (char c in columnLetter)
            {
                if (c < 'A' || c > 'Z')
                    return -1;

                index = index * 26 + (c - 'A' + 1);
            }
            return index - 1; // zero‑based
        }
    }
}