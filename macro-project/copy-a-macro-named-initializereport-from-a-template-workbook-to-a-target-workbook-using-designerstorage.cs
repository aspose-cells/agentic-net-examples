// Title: Copy the VBA macro "InitializeReport" and its DesignerStorage from a template .xlsm workbook to another workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy VBA macro from one .xlsm to another preserving designer storage | How to transfer a specific macro named InitializeReport between macro-enabled workbooks with Aspose.Cells | Copy VBA module and its designer data using Aspose.Cells VbaProject in C# | Overwrite existing VBA module in target workbook with macro code using Aspose.Cells | Retrieve and add DesignerStorage for a VBA module with Aspose.Cells .NET
// Tags: Aspose.Cells copy VBA module | Aspose.Cells DesignerStorage transfer | C# copy macro between .xlsm files | overwrite VBA module Aspose.Cells | add designer storage to VBA module

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace CopyMacroWithDesignerStorage
{
    // The example loads a macro‑enabled template workbook, locates the VBA module containing the "InitializeReport" macro, extracts its code and any associated DesignerStorage, then creates or loads a target workbook. It either overwrites an existing module or adds a new one with the same type, copies the DesignerStorage if present, and saves the result as a macro‑enabled .xlsm file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the template and target workbooks.
            // Adjust these paths as needed or pass them via command‑line arguments.
            string templatePath = "Template.xlsm";
            string targetPath = "Target.xlsm";

            // Validate template file existence.
            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Template workbook not found: {templatePath}");
                return;
            }

            try
            {
                // Load the template workbook (must be macro‑enabled).
                Workbook templateWb = new Workbook(templatePath);
                VbaProject templateVba = templateWb.VbaProject;
                VbaModuleCollection templateModules = templateVba.Modules;

                // Locate the module that contains the macro named "InitializeReport".
                VbaModule sourceModule = null;
                foreach (VbaModule mod in templateModules)
                {
                    if (!string.IsNullOrEmpty(mod.Codes) &&
                        (mod.Codes.IndexOf("Sub InitializeReport", StringComparison.OrdinalIgnoreCase) >= 0 ||
                         mod.Codes.IndexOf("Function InitializeReport", StringComparison.OrdinalIgnoreCase) >= 0))
                    {
                        sourceModule = mod;
                        break;
                    }
                }

                if (sourceModule == null)
                {
                    Console.WriteLine("Macro \"InitializeReport\" was not found in the template workbook.");
                    return;
                }

                Console.WriteLine($"Found macro in module \"{sourceModule.Name}\" of type {sourceModule.Type}.");

                // Retrieve designer storage (if any) for the source module.
                byte[] designerData = null;
                try
                {
                    designerData = templateModules.GetDesignerStorage(sourceModule.Name);
                    if (designerData != null)
                    {
                        Console.WriteLine($"Designer storage for module \"{sourceModule.Name}\" retrieved (size: {designerData.Length} bytes).");
                    }
                    else
                    {
                        Console.WriteLine("No designer storage associated with the source module.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error retrieving designer storage: {ex.Message}");
                }

                // Load or create the target workbook.
                Workbook targetWb;
                if (File.Exists(targetPath))
                {
                    targetWb = new Workbook(targetPath);
                }
                else
                {
                    // Create a new workbook and ensure it is saved as macro‑enabled later.
                    targetWb = new Workbook();
                }

                VbaProject targetVba = targetWb.VbaProject;
                VbaModuleCollection targetModules = targetVba.Modules;

                // Determine if a module with the same name already exists in the target.
                VbaModule existingTargetModule = null;
                foreach (VbaModule mod in targetModules)
                {
                    if (string.Equals(mod.Name, sourceModule.Name, StringComparison.OrdinalIgnoreCase))
                    {
                        existingTargetModule = mod;
                        break;
                    }
                }

                if (existingTargetModule != null)
                {
                    Console.WriteLine($"A module named \"{sourceModule.Name}\" already exists in the target workbook. It will be overwritten.");
                    // Overwrite the code.
                    existingTargetModule.Codes = sourceModule.Codes;
                    // Overwrite designer storage if present.
                    if (designerData != null)
                    {
                        targetModules.AddDesignerStorage(sourceModule.Name, designerData);
                    }
                }
                else
                {
                    // Add a new module of the same type as the source.
                    int newIndex = targetModules.Add(sourceModule.Type, sourceModule.Name);
                    VbaModule newModule = targetModules[newIndex];
                    newModule.Codes = sourceModule.Codes;
                    Console.WriteLine($"Added new module \"{newModule.Name}\" of type {newModule.Type} to target workbook.");

                    // Add designer storage if it exists.
                    if (designerData != null)
                    {
                        targetModules.AddDesignerStorage(newModule.Name, designerData);
                        Console.WriteLine("Designer storage added to the new module.");
                    }
                }

                // Save the target workbook as a macro‑enabled file.
                targetWb.Save(targetPath, SaveFormat.Xlsm);
                Console.WriteLine($"Macro \"InitializeReport\" successfully copied to \"{targetPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
