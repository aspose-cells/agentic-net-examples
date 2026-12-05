// Title: C# console utility to detect password‑protected Excel files using Aspose.Cells
// Common Searches: C# program to list encrypted Excel workbooks with Aspose.Cells | How to determine if an .xlsx file is password protected using Aspose.Cells | Command‑line tool for detecting password‑protected spreadsheets in C# | Identify encrypted Excel files in a folder using Aspose.Cells API | Check Workbook.Settings.IsEncrypted property in a C# batch file scanner
// Tags: Aspose.Cells workbook encryption detection | C# batch Excel password check | Workbook.Settings.IsEncrypted usage | handle password required exception Aspose.Cells | list encrypted spreadsheet files programmatically

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace EncryptedFileDetector
{
    // A console application that accepts multiple file paths, loads each with Aspose.Cells Workbook, and determines whether the workbook is password‑protected by inspecting Workbook.Settings.IsEncrypted or catching a password‑required exception. Encrypted files are collected, reported individually, and summarized at the end.
    class Program
    {
        /// <param name="args">File paths to be examined.</param>
        static void Main(string[] args)
        {
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: EncryptedFileDetector <filePath1> <filePath2> ...");
                return;
            }

            List<string> encryptedFiles = new List<string>();

            foreach (string rawPath in args)
            {
                string filePath = rawPath.Trim('\"'); // Remove possible surrounding quotes

                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"[Warning] File not found: {filePath}");
                    continue;
                }

                try
                {
                    bool isEncrypted = false;

                    try
                    {
                        // Attempt to load the workbook. If the file is not encrypted this succeeds.
                        using (Workbook wb = new Workbook(filePath))
                        {
                            // For non‑encrypted files Settings.IsEncrypted will be false.
                            isEncrypted = wb.Settings.IsEncrypted;
                        }
                    }
                    catch (Exception loadEx)
                    {
                        // If loading fails because a password is required, treat it as encrypted.
                        // Aspose.Cells throws an exception whose message contains the word "password".
                        if (loadEx.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            isEncrypted = true;
                        }
                        else
                        {
                            // Re‑throw other unexpected errors to be handled by the outer catch.
                            throw;
                        }
                    }

                    if (isEncrypted)
                    {
                        encryptedFiles.Add(filePath);
                        Console.WriteLine($"[Encrypted] {filePath}");
                    }
                    else
                    {
                        Console.WriteLine($"[Not Encrypted] {filePath}");
                    }
                }
                catch (Exception ex)
                {
                    // Report any error that occurs while processing the file.
                    Console.WriteLine($"[Error] Could not process \"{filePath}\": {ex.Message}");
                }
            }

            Console.WriteLine();
            Console.WriteLine("=== Summary ===");
            Console.WriteLine($"Total files examined: {args.Length}");
            Console.WriteLine($"Encrypted files found: {encryptedFiles.Count}");

            if (encryptedFiles.Count > 0)
            {
                Console.WriteLine("List of encrypted files:");
                foreach (string encFile in encryptedFiles)
                {
                    Console.WriteLine(encFile);
                }
            }
            else
            {
                Console.WriteLine("No encrypted files were detected.");
            }
        }
    }
}
