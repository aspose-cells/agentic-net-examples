using System;
using System.IO;
using Aspose.Cells;

namespace XmlMapBackupDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the demo.
        /// The program demonstrates how to create a backup copy of an Excel workbook
        /// before performing any modifications on its XML maps. In case of an error,
        /// the original file can be restored from the backup.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Determine source workbook path
            // -----------------------------------------------------------------
            string sourcePath;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                sourcePath = args[0];
            }
            else
            {
                // Default demo file – ensure this file exists in the executable folder
                sourcePath = "DemoWorkbook.xlsx";
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Source workbook not found: {sourcePath}");
                    return;
                }
            }

            // -----------------------------------------------------------------
            // 2. Create a backup copy (file based backup)
            // -----------------------------------------------------------------
            string backupPath = Path.Combine(
                Path.GetDirectoryName(sourcePath) ?? string.Empty,
                Path.GetFileNameWithoutExtension(sourcePath) + "_backup" + Path.GetExtension(sourcePath));

            try
            {
                // Overwrite any existing backup to guarantee a fresh copy
                File.Copy(sourcePath, backupPath, true);
                Console.WriteLine($"Backup created at: {backupPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create backup: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Load the workbook and modify its XML maps
            // -----------------------------------------------------------------
            Workbook workbook = null;
            try
            {
                workbook = new Workbook(sourcePath);
                Console.WriteLine("Workbook loaded successfully.");

                // Example modification 1: Add a new XML map from an XSD schema string
                string xmlSchema = @"<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
                                        <xs:element name='Data'>
                                            <xs:complexType>
                                                <xs:sequence>
                                                    <xs:element name='Item' maxOccurs='unbounded'>
                                                        <xs:complexType>
                                                            <xs:sequence>
                                                                <xs:element name='Name' type='xs:string'/>
                                                                <xs:element name='Value' type='xs:integer'/>
                                                            </xs:sequence>
                                                        </xs:complexType>
                                                    </xs:element>
                                                </xs:sequence>
                                            </xs:complexType>
                                        </xs:element>
                                    </xs:schema>";

                // Add the XML map; the method returns the index of the newly added map
                int newMapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                XmlMap newMap = workbook.Worksheets.XmlMaps[newMapIndex];
                newMap.Name = "DemoMap";
                Console.WriteLine($"Added new XmlMap with name '{newMap.Name}' at index {newMapIndex}.");

                // Example modification 2: Rename the first existing XML map (if any)
                if (workbook.Worksheets.XmlMaps.Count > 0)
                {
                    XmlMap firstMap = workbook.Worksheets.XmlMaps[0];
                    string originalName = firstMap.Name;
                    firstMap.Name = originalName + "_Modified";
                    Console.WriteLine($"Renamed XmlMap '{originalName}' to '{firstMap.Name}'.");
                }
                else
                {
                    Console.WriteLine("No existing XmlMap found to rename.");
                }

                // Save the modified workbook (overwrite original)
                workbook.Save(sourcePath);
                Console.WriteLine("Modifications saved to the original workbook.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during XML map modification: {ex.Message}");
                // -----------------------------------------------------------------
                // 4. Rollback: restore the original file from backup
                // -----------------------------------------------------------------
                try
                {
                    File.Copy(backupPath, sourcePath, true);
                    Console.WriteLine("Rollback successful – original workbook restored from backup.");
                }
                catch (Exception rollbackEx)
                {
                    Console.WriteLine($"Rollback failed: {rollbackEx.Message}");
                }

                return;
            }
            finally
            {
                // -----------------------------------------------------------------
                // 5. Cleanup: optionally delete the backup if everything succeeded
                // -----------------------------------------------------------------
                if (File.Exists(backupPath))
                {
                    try
                    {
                        File.Delete(backupPath);
                        Console.WriteLine("Backup file deleted after successful operation.");
                    }
                    catch (Exception cleanupEx)
                    {
                        Console.WriteLine($"Could not delete backup file: {cleanupEx.Message}");
                    }
                }
            }

            Console.WriteLine("Program completed.");
        }
    }
}