// Title: How to create a timestamped backup of an Excel workbook before updating external link paths with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells create backup of workbook before changing external link DataSource | timestamped copy of Excel file using Aspose.Cells prior to modifying external links | programmatically backup Excel workbook and update external link paths with Aspose.Cells .NET | Aspose.Cells external link collection update after backing up workbook in C# | save original workbook to backup folder before altering external links using Aspose.Cells
// Tags: timestamped workbook backup Aspose.Cells | update external link DataSource Aspose.Cells | create backup folder C# Aspose.Cells | modify external links Excel .NET | Aspose.Cells workbook AbsolutePath setting

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookExternalLinkBackup
{
    // A C# console utility that accepts a source Excel file, optional backup directory, and optional new external link path. It creates the backup folder if needed, copies the workbook to a timestamped backup file, loads the workbook with Aspose.Cells, iterates through the ExternalLinkCollection to replace each DataSource with the new path, sets the workbook's AbsolutePath for correct relative resolution, saves the changes back to the original file, and disposes resources while handling errors.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: WorkbookExternalLinkBackup <sourceWorkbookPath> [backupFolder] [newExternalLinkPath]");
                return;
            }

            string sourcePath = args[0];
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source workbook not found at '{sourcePath}'.");
                return;
            }

            // Determine backup folder
            string backupFolder = args.Length > 1 ? args[1] : Path.Combine(Path.GetDirectoryName(sourcePath) ?? "", "Backup");
            try
            {
                Directory.CreateDirectory(backupFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating backup folder '{backupFolder}': {ex.Message}");
                return;
            }

            // Build backup file name (timestamped to avoid overwriting previous backups)
            string backupFileName = $"{Path.GetFileNameWithoutExtension(sourcePath)}_backup_{DateTime.Now:yyyyMMdd_HHmmss}{Path.GetExtension(sourcePath)}";
            string backupFilePath = Path.Combine(backupFolder, backupFileName);

            // Perform the physical backup copy
            try
            {
                File.Copy(sourcePath, backupFilePath, overwrite: false);
                Console.WriteLine($"Backup created at: {backupFilePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating backup: {ex.Message}");
                return;
            }

            // Load the workbook for modification
            Workbook workbook = null;
            try
            {
                workbook = new Workbook(sourcePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // If a new external link path is supplied, update all external links
            if (args.Length > 2)
            {
                string newExternalPath = args[2];
                Console.WriteLine($"Updating external link paths to: {newExternalPath}");

                ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;
                if (externalLinks == null || externalLinks.Count == 0)
                {
                    Console.WriteLine("No external links found in the workbook.");
                }
                else
                {
                    for (int i = 0; i < externalLinks.Count; i++)
                    {
                        // The DataSource property holds the file name of the external link.
                        // We replace it with the new path supplied by the user.
                        string oldPath = externalLinks[i].DataSource;
                        externalLinks[i].DataSource = newExternalPath;
                        Console.WriteLine($"External link #{i + 1}: \"{oldPath}\" => \"{newExternalPath}\"");
                    }

                    // Optionally, set AbsolutePath so that relative references resolve correctly.
                    // AbsolutePath is used only for external links.
                    workbook.AbsolutePath = Path.GetDirectoryName(sourcePath) ?? "";
                }

                // Save the modified workbook (overwrites the original file)
                try
                {
                    workbook.Save(sourcePath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved with updated external links at: {sourcePath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving modified workbook: {ex.Message}");
                }
            }
            else
            {
                Console.WriteLine("No new external link path provided; workbook was only backed up.");
            }

            // Clean up
            workbook?.Dispose();
        }
    }
}
