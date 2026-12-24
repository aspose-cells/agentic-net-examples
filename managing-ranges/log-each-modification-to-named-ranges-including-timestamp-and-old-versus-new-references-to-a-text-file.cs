using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace NamedRangeLogger
{
    class Program
    {
        // Path to the workbook to work with
        private const string WorkbookPath = "Sample.xlsx";

        // Path to the log file
        private const string LogFilePath = "named_range_log.txt";

        static void Main(string[] args)
        {
            // Ensure the log file exists and start fresh for this run
            File.WriteAllText(LogFilePath,
                $"--- Named Range Modification Log - {DateTime.Now:yyyy-MM-dd HH:mm:ss} ---{Environment.NewLine}");

            // Load or create a workbook
            Workbook workbook = LoadOrCreateWorkbook(WorkbookPath);

            // Capture the initial state of all named ranges
            Dictionary<string, string> previousState = CaptureNamedRanges(workbook);

            // Example modifications -------------------------------------------------
            // 1. Add a new named range
            ModifyNamedRange_Add(workbook, "NewRange", "Sheet1!$A$1:$B$2", previousState);

            // 2. Change the reference of an existing named range (if it exists)
            ModifyNamedRange_ChangeReference(workbook, "ExistingRange", "Sheet1!$C$1:$D$4", previousState);

            // 3. Delete a named range (if it exists)
            ModifyNamedRange_Delete(workbook, "ObsoleteRange", previousState);
            // -----------------------------------------------------------------------

            // Save the workbook after modifications
            try
            {
                workbook.Save(WorkbookPath);
                LogInfo($"Workbook saved to \"{WorkbookPath}\".");
            }
            catch (Exception ex)
            {
                LogError($"Failed to save workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Loads an existing workbook or creates a new one if the file does not exist.
        /// </summary>
        private static Workbook LoadOrCreateWorkbook(string path)
        {
            try
            {
                if (File.Exists(path))
                {
                    LogInfo($"Loading workbook from \"{path}\".");
                    return new Workbook(path);
                }
                else
                {
                    LogInfo($"Workbook not found. Creating a new workbook.");
                    Workbook wb = new Workbook();
                    // Ensure at least one worksheet exists
                    wb.Worksheets[0].Name = "Sheet1";
                    wb.Save(path);
                    LogInfo($"New workbook created and saved to \"{path}\".");
                    return wb;
                }
            }
            catch (Exception ex)
            {
                LogError($"Error loading/creating workbook: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Captures the current named ranges (name -> RefersTo) into a dictionary.
        /// </summary>
        private static Dictionary<string, string> CaptureNamedRanges(Workbook workbook)
        {
            var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                NameCollection names = workbook.Worksheets.Names;
                foreach (Name name in names)
                {
                    dict[name.Text] = name.RefersTo;
                }
                LogInfo($"Captured {dict.Count} existing named range(s).");
            }
            catch (Exception ex)
            {
                LogError($"Failed to capture named ranges: {ex.Message}");
            }
            return dict;
        }

        /// <summary>
        /// Adds a new named range and logs the addition.
        /// </summary>
        private static void ModifyNamedRange_Add(Workbook workbook, string name, string refersTo, Dictionary<string, string> previousState)
        {
            try
            {
                // Check if the name already exists
                if (previousState.ContainsKey(name))
                {
                    LogInfo($"Named range \"{name}\" already exists. Skipping addition.");
                    return;
                }

                // Ensure the RefersTo string starts with '=' as required by Aspose.Cells
                string fullRef = refersTo.StartsWith("=") ? refersTo : "=" + refersTo;

                NameCollection names = workbook.Worksheets.Names;
                int index = names.Add(name);
                Name newName = names[index];
                newName.RefersTo = fullRef;

                LogChange(name, oldRef: null, newRef: fullRef, action: "Added");
                // Update the snapshot
                previousState[name] = fullRef;
            }
            catch (Exception ex)
            {
                LogError($"Error adding named range \"{name}\": {ex.Message}");
            }
        }

        /// <summary>
        /// Changes the RefersTo of an existing named range and logs the modification.
        /// </summary>
        private static void ModifyNamedRange_ChangeReference(Workbook workbook, string name, string newRefersTo, Dictionary<string, string> previousState)
        {
            try
            {
                NameCollection names = workbook.Worksheets.Names;
                // Retrieve the named range; indexer returns null if not found
                Name target = names[name];
                if (target == null)
                {
                    LogInfo($"Named range \"{name}\" does not exist. Skipping modification.");
                    return;
                }

                // Ensure proper format
                string newFullRef = newRefersTo.StartsWith("=") ? newRefersTo : "=" + newRefersTo;
                string oldRef = target.RefersTo;

                if (string.Equals(oldRef, newFullRef, StringComparison.OrdinalIgnoreCase))
                {
                    LogInfo($"Named range \"{name}\" already refers to \"{newFullRef}\". No change needed.");
                    return;
                }

                target.RefersTo = newFullRef;
                LogChange(name, oldRef, newFullRef, action: "Modified");
                // Update the snapshot
                previousState[name] = newFullRef;
            }
            catch (Exception ex)
            {
                LogError($"Error modifying named range \"{name}\": {ex.Message}");
            }
        }

        /// <summary>
        /// Deletes an existing named range and logs the deletion.
        /// </summary>
        private static void ModifyNamedRange_Delete(Workbook workbook, string name, Dictionary<string, string> previousState)
        {
            try
            {
                NameCollection names = workbook.Worksheets.Names;
                Name target = names[name];
                if (target == null)
                {
                    LogInfo($"Named range \"{name}\" does not exist. Skipping deletion.");
                    return;
                }

                string oldRef = target.RefersTo;
                names.Remove(name);
                LogChange(name, oldRef, newRef: null, action: "Deleted");
                // Remove from snapshot
                previousState.Remove(name);
            }
            catch (Exception ex)
            {
                LogError($"Error deleting named range \"{name}\": {ex.Message}");
            }
        }

        /// <summary>
        /// Writes a change entry to the log file.
        /// </summary>
        private static void LogChange(string name, string? oldRef, string? newRef, string action)
        {
            string timestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff");
            string entry = $"{timestamp} | {action} | Name: \"{name}\" | Old RefersTo: \"{oldRef ?? "null"}\" | New RefersTo: \"{newRef ?? "null"}\"";
            AppendLine(entry);
        }

        /// <summary>
        /// Writes an informational message to the log file.
        /// </summary>
        private static void LogInfo(string message)
        {
            string timestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff");
            AppendLine($"{timestamp} | INFO | {message}");
        }

        /// <summary>
        /// Writes an error message to the log file.
        /// </summary>
        private static void LogError(string message)
        {
            string timestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff");
            AppendLine($"{timestamp} | ERROR | {message}");
        }

        /// <summary>
        /// Appends a line to the log file, creating the file if necessary.
        /// </summary>
        private static void AppendLine(string line)
        {
            try
            {
                File.AppendAllText(LogFilePath, line + Environment.NewLine);
            }
            catch
            {
                // If logging fails we cannot do much else; swallow to avoid secondary crashes.
            }
        }
    }
}