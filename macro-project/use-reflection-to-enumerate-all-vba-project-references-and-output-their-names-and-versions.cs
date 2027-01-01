using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaReferenceEnumerator
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsVbaReferenceEnumerator <path-to-macro-enabled-workbook.xlsm>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook (must be a macro-enabled format to contain a VBA project)
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project; it may be null if the workbook has no VBA project
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Get the collection of references
                VbaProjectReferenceCollection references = vbaProject.References;
                if (references == null || references.Count == 0)
                {
                    Console.WriteLine("No VBA project references found.");
                    return;
                }

                Console.WriteLine($"Found {references.Count} VBA project reference(s):");
                Console.WriteLine();

                // Enumerate each reference using reflection
                foreach (VbaProjectReference reference in references)
                {
                    Type refType = reference.GetType();

                    // Try to obtain a "Name" property (most likely exists)
                    PropertyInfo nameProp = refType.GetProperty("Name", BindingFlags.Public | BindingFlags.Instance);
                    string name = nameProp != null ? nameProp.GetValue(reference)?.ToString() ?? "<null>" : "<Name property not found>";

                    // Try to obtain a "Version" property – not guaranteed to exist
                    PropertyInfo versionProp = refType.GetProperty("Version", BindingFlags.Public | BindingFlags.Instance);
                    string version = versionProp != null ? versionProp.GetValue(reference)?.ToString() ?? "<null>" : "<Version property not available>";

                    // If a version property does not exist, attempt to parse it from the LibId if possible
                    if (versionProp == null)
                    {
                        PropertyInfo libIdProp = refType.GetProperty("LibId", BindingFlags.Public | BindingFlags.Instance);
                        if (libIdProp != null)
                        {
                            string libId = libIdProp.GetValue(reference)?.ToString() ?? string.Empty;
                            // Very naive extraction: look for a pattern like "Version=1.0" or similar
                            // This is just a fallback; real parsing would depend on the actual format.
                            int verIdx = libId.IndexOf("Version=", StringComparison.OrdinalIgnoreCase);
                            if (verIdx >= 0)
                            {
                                int start = verIdx + "Version=".Length;
                                int end = libId.IndexOf(';', start);
                                if (end < 0) end = libId.Length;
                                version = libId.Substring(start, end - start);
                            }
                        }
                    }

                    Console.WriteLine($"Reference Name : {name}");
                    Console.WriteLine($"Reference Version : {version}");
                    Console.WriteLine(new string('-', 40));
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}