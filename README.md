 **Excel Combination Generator Add-in**

An Excel VBA add-in that generates and lists all possible combinations of selected items, rather than just calculating the number of combinations.

Supports single and multiple input lists using the mathematical nCr method. Includes a ready-to-use Excel Add-in (".xlam") and complete VBA source code (".bas").

---

**🛠️ 1. Excel Add-in Installation Guide**

Follow the visual instructions below to install the COMBO Add-in in Microsoft Excel.

![Excel COMBO Add-in Installation Guide](./installation-guide.png)

**Installation Steps**

1. Download "ComboAddin.xlam" from this repository.
2. Open Microsoft Excel Desktop.
3. Navigate to File → Options → Add-ins.
4. At the bottom, select Excel Add-ins and click Go.
5. Click Browse and select "ComboAddin.xlam".
6. Make sure the COMBO Add-in is checked.
7. Click OK to complete the installation.
8. If Excel displays a security warning, enable the content only if you trust the downloaded file and its source.

---

**💻 2. VBA Source Code**

The complete VBA source code is included in this repository.

Source file: "ComboAddin_Source.bas"

You can view the complete VBA code directly on GitHub without downloading it.

**How to View the VBA Code**

1. Open "ComboAddin_Source.bas" in this repository.
2. GitHub will display the readable VBA source code.
3. You can inspect the complete source code directly on GitHub.
4. Download the ".bas" file if you want to save or modify it.

---

**📘 3. VBA Source Code Installation Guide**

Follow the visual guide below to view, download and import the VBA source code into Excel.

![VBA Source Code Installation Guide](./vba-source-guide.png)

**How to Import VBA Code into Excel**

1. Open Microsoft Excel Desktop.
2. Press "Alt + F11" to open the VBA Editor.
3. Select File → Import File.
4. Choose "ComboAddin_Source.bas".
5. The VBA module will appear in the Project Explorer.

Note: The ".bas" file contains the readable VBA source code, while the ".xlam" file is the ready-to-use Excel Add-in.

---
.

**📝 4. Usage Examples**

**Example 1: Single Input List**

Formula:

=COMBO(A1:A4,2)

**Input:**

Items

Apple

Banana

Orange

Mango

**Output:**

Apple-Banana

Apple-Orange

Apple-Mango

Banana-Orange

Banana-Mango

Orange-Mango

**Example 2: Multiple Input Lists**

The function also supports multiple input ranges.

Formula:

=COMBO(A1:A4,B1:B3,2)

The final argument specifies the total number of items in each combination.

The function generates combinations across the supplied lists according to its allocation rules.

---
.
 **📜 License**

This project is licensed under the MIT License.

You are free to use, copy, modify, merge, publish, distribute, sublicense and sell copies of the software, subject to the conditions of the MIT License.

See the "LICENSE" file for details.

---
.
**Thought and Execution**

**Ilavarasan with the help of Gemini**
