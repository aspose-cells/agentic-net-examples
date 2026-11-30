// Title: How to verify that a decrypted Excel workbook retains all cell comments and data validation rules using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# compare comments in original and decrypted workbook | Validate data validation rules after removing password protection with Aspose.Cells | Check if cell comments are preserved when loading an encrypted XLSX file in Aspose.Cells | C# code to ensure workbook decryption keeps comments and validations using Aspose.Cells | How to compare worksheet validations between encrypted and decrypted Excel files in .NET
// Tags: workbook comment comparison Aspose.Cells | data validation integrity after decryption Aspose.Cells | load encrypted XLSX password Aspose.Cells | save decrypted workbook memory stream Aspose.Cells | worksheet validation mapping C#

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ValidateDecryption
{
    // The example loads an encrypted XLSX workbook with a password, saves it to a memory stream without a password to produce a decrypted version, reloads the decrypted workbook, and then iterates through each worksheet to compare comment counts, locations, and text as well as data validation rules, reporting any mismatches to confirm that decryption preserves comments and validations.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the source (encrypted) workbook and the password used for encryption.
            const string encryptedFilePath = "encrypted.xlsx";
            const string password = "myPassword";

            // Validate that the source file exists.
            if (!File.Exists(encryptedFilePath))
            {
                Console.WriteLine($"Error: Encrypted workbook not found at path '{encryptedFilePath}'.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load the encrypted workbook using the password.
                // ------------------------------------------------------------
                var loadOptions = new LoadOptions(LoadFormat.Xlsx) { Password = password };
                Workbook encryptedWb = new Workbook(encryptedFilePath, loadOptions);
                Console.WriteLine("Encrypted workbook loaded successfully.");

                // ------------------------------------------------------------
                // 2. Save the workbook to a memory stream without a password
                //    (this produces the decrypted version).
                // ------------------------------------------------------------
                using (MemoryStream decryptedStream = new MemoryStream())
                {
                    encryptedWb.Save(decryptedStream, SaveFormat.Xlsx);
                    decryptedStream.Position = 0; // Reset stream for reading.

                    // ------------------------------------------------------------
                    // 3. Load the decrypted workbook from the memory stream.
                    // ------------------------------------------------------------
                    Workbook decryptedWb = new Workbook(decryptedStream);
                    Console.WriteLine("Decrypted workbook loaded successfully.");

                    // ------------------------------------------------------------
                    // 4. Validate that comments and data validations are identical.
                    // ------------------------------------------------------------
                    bool allCommentsMatch = CompareComments(encryptedWb, decryptedWb);
                    bool allValidationsMatch = CompareValidations(encryptedWb, decryptedWb);

                    Console.WriteLine();
                    Console.WriteLine("=== Validation Summary ===");
                    Console.WriteLine($"Comments retained: {(allCommentsMatch ? "YES" : "NO")}");
                    Console.WriteLine($"Data validations retained: {(allValidationsMatch ? "YES" : "NO")}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static bool CompareComments(Workbook original, Workbook decrypted)
        {
            bool allMatch = true;

            try
            {
                int sheetCount = original.Worksheets.Count;
                if (sheetCount != decrypted.Worksheets.Count)
                {
                    Console.WriteLine($"Mismatch in worksheet count: original={sheetCount}, decrypted={decrypted.Worksheets.Count}");
                    return false;
                }

                for (int i = 0; i < sheetCount; i++)
                {
                    Worksheet wsOrig = original.Worksheets[i];
                    Worksheet wsDec = decrypted.Worksheets[i];

                    int origCount = wsOrig.Comments.Count;
                    int decCount = wsDec.Comments.Count;

                    if (origCount != decCount)
                    {
                        Console.WriteLine($"Worksheet '{wsOrig.Name}': comment count mismatch (original={origCount}, decrypted={decCount})");
                        allMatch = false;
                        // Continue to compare whatever comments exist.
                    }

                    // Build a lookup of decrypted comments by cell address for fast access.
                    var decCommentsLookup = new Dictionary<string, Comment>();
                    for (int c = 0; c < decCount; c++)
                    {
                        Comment decComment = wsDec.Comments[c];
                        string address = CellsHelper.CellIndexToName(decComment.Row, decComment.Column);
                        decCommentsLookup[address] = decComment;
                    }

                    for (int c = 0; c < origCount; c++)
                    {
                        Comment origComment = wsOrig.Comments[c];
                        string address = CellsHelper.CellIndexToName(origComment.Row, origComment.Column);

                        if (!decCommentsLookup.TryGetValue(address, out Comment decComment))
                        {
                            Console.WriteLine($"Worksheet '{wsOrig.Name}': missing comment at cell {address} in decrypted workbook.");
                            allMatch = false;
                            continue;
                        }

                        if (origComment.Note != decComment.Note)
                        {
                            Console.WriteLine($"Worksheet '{wsOrig.Name}': comment text mismatch at cell {address}.");
                            Console.WriteLine($"   Original: \"{origComment.Note}\"");
                            Console.WriteLine($"   Decrypted: \"{decComment.Note}\"");
                            allMatch = false;
                        }
                    }
                }

                if (allMatch)
                    Console.WriteLine("All comments are identical between original and decrypted workbooks.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while comparing comments: " + ex.Message);
                allMatch = false;
            }

            return allMatch;
        }

        private static bool CompareValidations(Workbook original, Workbook decrypted)
        {
            bool allMatch = true;

            try
            {
                int sheetCount = original.Worksheets.Count;
                if (sheetCount != decrypted.Worksheets.Count)
                {
                    Console.WriteLine($"Mismatch in worksheet count for validations: original={sheetCount}, decrypted={decrypted.Worksheets.Count}");
                    return false;
                }

                for (int i = 0; i < sheetCount; i++)
                {
                    Worksheet wsOrig = original.Worksheets[i];
                    Worksheet wsDec = decrypted.Worksheets[i];

                    ValidationCollection origVals = wsOrig.Validations;
                    ValidationCollection decVals = wsDec.Validations;

                    if (origVals.Count != decVals.Count)
                    {
                        Console.WriteLine($"Worksheet '{wsOrig.Name}': validation count mismatch (original={origVals.Count}, decrypted={decVals.Count})");
                        allMatch = false;
                    }

                    // Map decrypted validations per cell for quick lookup.
                    var decValidationMap = new Dictionary<(int row, int col), Validation>();
                    for (int v = 0; v < decVals.Count; v++)
                    {
                        Validation dv = decVals[v];
                        foreach (CellArea area in dv.Areas)
                        {
                            for (int r = area.StartRow; r <= area.EndRow; r++)
                            {
                                for (int c = area.StartColumn; c <= area.EndColumn; c++)
                                {
                                    decValidationMap[(r, c)] = dv;
                                }
                            }
                        }
                    }

                    // Compare each original validation cell.
                    for (int v = 0; v < origVals.Count; v++)
                    {
                        Validation ov = origVals[v];
                        foreach (CellArea area in ov.Areas)
                        {
                            for (int r = area.StartRow; r <= area.EndRow; r++)
                            {
                                for (int c = area.StartColumn; c <= area.EndColumn; c++)
                                {
                                    if (!decValidationMap.TryGetValue((r, c), out Validation dv))
                                    {
                                        Console.WriteLine($"Worksheet '{wsOrig.Name}': missing validation at cell {CellIndexToName(r, c)} in decrypted workbook.");
                                        allMatch = false;
                                        continue;
                                    }

                                    // Compare core properties.
                                    if (ov.Type != dv.Type ||
                                        ov.Formula1 != dv.Formula1 ||
                                        ov.Formula2 != dv.Formula2)
                                    {
                                        Console.WriteLine($"Worksheet '{wsOrig.Name}': validation mismatch at cell {CellIndexToName(r, c)}.");
                                        Console.WriteLine($"   Original: Type={ov.Type}, Formula1=\"{ov.Formula1}\", Formula2=\"{ov.Formula2}\"");
                                        Console.WriteLine($"   Decrypted: Type={dv.Type}, Formula1=\"{dv.Formula1}\", Formula2=\"{dv.Formula2}\"");
                                        allMatch = false;
                                    }
                                }
                            }
                        }
                    }
                }

                if (allMatch)
                    Console.WriteLine("All data validations are identical between original and decrypted workbooks.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while comparing validations: " + ex.Message);
                allMatch = false;
            }

            return allMatch;
        }

        /// <summary>
        /// Helper to convert zero‑based row/column indexes to an A1 style address.
        /// </summary>
        private static string CellIndexToName(int row, int column)
        {
            return CellsHelper.CellIndexToName(row, column);
        }
    }
}
