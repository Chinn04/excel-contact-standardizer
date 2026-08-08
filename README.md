Absolutely — here is the **complete GitHub-ready README.md**, with **“Designed & Developed by Chinmayee”** added at the very end.

# 📞 Excel Contact Number Standardizer

A professional Windows desktop application built with **C#**, **.NET 8**, and **WPF** for automatically detecting, cleaning, and standardizing contact/mobile/phone numbers in Excel workbooks.

The application simplifies Excel data-cleaning workflows by automatically identifying relevant contact-number columns, normalizing their values, and generating a cleaned output workbook — without requiring manual editing of every contact number.

---

## ✨ Features

* 📊 **Excel Workbook Processing**

  * Supports `.xlsx` Excel workbooks.
  * Processes multiple worksheets automatically.

* 🔍 **Automatic Contact Column Detection**

  * Automatically identifies columns containing contact information.
  * Supports common headers such as:

    * `Contact`
    * `Contact No`
    * `Contact No_1`
    * `Contact No_2`
    * `Contact Number`
    * `Mobile`
    * `Mobile No`
    * `Mobile Number`
    * `Phone`
    * `Phone No`
    * `Cell`

* 🧹 **Contact Number Cleaning**

  * Removes unnecessary characters from contact numbers.
  * Extracts numeric values before formatting.

* ☎️ **Automatic Phone Number Formatting**

  * Converts detected contact numbers into a consistent format.

  **Example:**

  ```text
  Input:
  9876543210

  Output:
  (987) 654-3210
  ```

* 🛡️ **Intelligent Column Filtering**

  * Prevents unrelated identifier columns from being incorrectly detected as contact columns.
  * Columns containing identifiers such as `ID`, `Account`, or `PIN` can be excluded from contact detection.

* 🔧 **Excel Hyperlink Cleanup**

  * Handles malformed Excel hyperlink relationship entries before processing.
  * Helps prevent certain corrupted workbook structures from interrupting processing.

* 📑 **Multi-Sheet Support**

  * Scans all worksheets in the selected workbook.
  * Processes applicable contact columns independently.

* 💾 **Updated Workbook Export**

  * Generates a processed Excel workbook.
  * Provides a Windows Save dialog for selecting the output location.

* 🖥️ **Professional Windows UI**

  * Built using Windows Presentation Foundation (WPF).
  * Native Windows desktop experience.

* ⚡ **Responsive Processing**

  * Excel processing is performed asynchronously so the application remains responsive during larger operations.

* 📋 **Processing Log**

  * Displays processing information and detected columns directly in the application.

---

# 🖥️ Application Workflow

The application follows a simple workflow:

```text
┌───────────────────────┐
│   Select Excel File   │
└───────────┬───────────┘
            │
            ▼
┌───────────────────────┐
│ Detect Contact Fields │
└───────────┬───────────┘
            │
            ▼
┌───────────────────────┐
│ Clean & Format Values │
└───────────┬───────────┘
            │
            ▼
┌───────────────────────┐
│ Save Updated Workbook │
└───────────────────────┘
```

---

# 📂 Step 1 — Select Excel File

Click the:

**Browse...**

button and select an `.xlsx` file.

The application displays the selected file and enables the processing functionality.

Example:

```text
Selected File:
C:\Users\User\Documents\Customers.xlsx
```

---

# ⚙️ Step 2 — Process & Standardize Contacts

Click:

**Process & Standardize Contacts**

The application performs the following operations:

1. Creates a temporary working copy.
2. Checks the Excel workbook structure.
3. Cleans problematic hyperlink relationship entries when required.
4. Opens the workbook.
5. Scans all worksheets.
6. Reads the header row.
7. Detects contact/mobile/phone columns.
8. Reads contact-number values.
9. Removes unwanted characters.
10. Extracts numeric values.
11. Applies the configured phone-number formatting.
12. Saves the processed workbook.

---

# 💾 Step 3 — Save Updated Excel File

After successful processing, click:

**Download Updated File**

A Windows Save dialog appears.

The default output name follows:

```text
OriginalFile_formatted.xlsx
```

### Example

```text
Customers.xlsx
      ↓
Customers_formatted.xlsx
```

The user can select the desired output folder and filename.

---

# ☎️ Phone Number Standardization

The application removes unnecessary characters before applying the formatting logic.

### Example

| Original Value   | Standardized Value |
| ---------------- | ------------------ |
| `9876543210`     | `(987) 654-3210`   |
| `987-654-3210`   | `(987) 654-3210`   |
| `987 654 3210`   | `(987) 654-3210`   |
| `(987) 654-3210` | `(987) 654-3210`   |

The formatting behavior depends on the number of numeric characters available in the value.

---

# 🔍 Automatic Contact Column Detection

Users do not need to manually specify which columns contain phone numbers.

The application analyzes worksheet headers and detects common contact-related column names.

### Supported examples

```text
Contact
Contact No
Contact No_1
Contact No_2
Contact Number
Mobile
Mobile No
Mobile Number
Phone
Phone No
Phone Number
Cell
```

Header normalization is performed before detection so that common variations can still be recognized.

---

# 🛡️ Intelligent Column Filtering

The application includes filtering logic to reduce incorrect contact-column detection.

For example, columns containing terms associated with unrelated identifiers can be excluded.

Examples:

```text
ID
Account
PIN
```

Therefore, a column such as:

```text
Account Number
```

should not automatically be interpreted as a contact-number field.

---

# 📑 Multi-Worksheet Processing

The application automatically scans every worksheet in the workbook.

For each worksheet:

```text
Worksheet
    │
    ├── Read Headers
    │
    ├── Detect Contact Columns
    │
    ├── Process Contact Values
    │
    └── Continue to Next Worksheet
```

If a worksheet does not contain a recognized contact column, its data remains unchanged.

---

# 🔧 Excel Hyperlink Repair

Excel workbooks are ZIP-based document packages containing XML files and relationship definitions.

Certain workbooks may contain malformed hyperlink relationship entries.

The application performs preprocessing on a temporary copy of the workbook and removes problematic relationship entries when required.

This helps the application process certain workbooks that could otherwise fail during Excel parsing.

The original input workbook is not directly modified during this preprocessing step.

---

# 🔒 Original File Protection

The application works with a temporary copy of the selected workbook during processing.

Conceptually:

```text
Original Excel
     │
     ▼
Temporary Copy
     │
     ▼
Process Workbook
     │
     ▼
Generate Updated Workbook
     │
     ▼
User Selects Save Location
```

This prevents the original input file from being directly overwritten during normal processing.

---

# 🛠️ Technology Stack

| Technology                | Purpose                            |
| ------------------------- | ---------------------------------- |
| **C#**                    | Application programming language   |
| **.NET 8**                | Application framework              |
| **WPF**                   | Windows desktop UI                 |
| **ClosedXML**             | Excel workbook processing          |
| **System.IO**             | File and directory operations      |
| **System.IO.Compression** | Excel package processing           |
| **Regular Expressions**   | Data cleaning and header detection |

---

# 📦 Project Dependency

The application uses:

### ClosedXML

ClosedXML provides functionality for reading, modifying, and saving Excel workbooks without requiring Microsoft Excel to be installed.

---

# 📁 Project Structure

```text
contact_proj/
│
├── contact_proj.csproj
├── Program.cs
│
├── bin/
│   ├── Debug/
│   └── Release/
│
└── obj/
```

---

## 📄 `Program.cs`

The main application source file contains functionality for:

* WPF application startup
* Main window creation
* File selection
* Excel workbook processing
* Contact-column detection
* Contact-number cleaning
* Phone-number formatting
* Hyperlink relationship cleanup
* Processing logs
* Save functionality
* UI state management
* Error handling

---

## 📄 `contact_proj.csproj`

The project configuration file defines:

* Target framework
* WPF configuration
* Application settings
* NuGet dependencies
* Build configuration

The application targets:

```xml
net8.0-windows
```

and uses WPF:

```xml
<UseWPF>true</UseWPF>
```

---

# 💻 System Requirements

## Operating System

* Windows 10
* Windows 11

Windows 11 is recommended for the best experience.

---

## Development Requirements

To build the project from source:

* .NET 8 SDK
* Visual Studio 2022 or later
* Windows development environment

---

# 🚀 Getting Started

## 1. Clone the Repository

```bash
git clone https://github.com/YOUR-USERNAME/YOUR-REPOSITORY.git
```

Navigate into the project directory:

```bash
cd contact_proj
```

---

## 2. Restore Dependencies

Run:

```bash
dotnet restore
```

This restores the required NuGet packages.

---

## 3. Build the Application

Run:

```bash
dotnet build -c Release
```

If the build succeeds, the application is ready to run or publish.

---

## 4. Run the Application

Run:

```bash
dotnet run
```

The WPF application will launch.

---

# 📦 Publish for Windows

The application can be published as a Windows x64 application.

Run:

```bash
dotnet publish -c Release -r win-x64 --self-contained true
```

The published application will normally be located at:

```text
bin\Release\net8.0-windows\win-x64\publish\
```

---

# 🖥️ Run the Published Application

Navigate to:

```text
bin\Release\net8.0-windows\win-x64\publish\
```

Then run:

```text
contact_proj.exe
```

Because the application can be published as **self-contained**, the target computer does not need a separately installed .NET 8 runtime for that published build.

---

# 📊 Example

Suppose the original Excel workbook contains:

| Name  | Contact No_1    | Contact No_2   |
| ----- | --------------- | -------------- |
| John  | `9876543210`    | `9123456789`   |
| David | `987-111-2222`  | `900 555 1234` |
| Sarah | `(888)123-4567` | `777.555.1234` |

After processing:

| Name  | Contact No_1     | Contact No_2     |
| ----- | ---------------- | ---------------- |
| John  | `(987) 654-3210` | `(912) 345-6789` |
| David | `(987) 111-2222` | `(900) 555-1234` |
| Sarah | `(888) 123-4567` | `(777) 555-1234` |

The exact output depends on the number of numeric characters present in each input value.

---

# 🧪 Error Handling

The application provides user feedback for common scenarios.

Examples include:

* No file selected
* Invalid file
* Missing input file
* Unsupported file type
* Excel processing failure
* Output save failure
* No recognized contact columns
* Unexpected workbook errors

Processing information is displayed through the application's log/status area.

---

# 📋 Supported Input

Currently supported:

```text
.xlsx
```

Example:

```text
customers.xlsx
contacts.xlsx
employee_data.xlsx
customer_database.xlsx
```

---

# 📤 Output

The application generates a new processed workbook.

Example:

```text
Input:
CustomerData.xlsx

Output:
CustomerData_formatted.xlsx
```

The output workbook retains the workbook's existing worksheets and data while applying the contact-number processing to recognized fields.

---

# 🎯 Use Cases

This application can be useful for:

### Customer Data

Cleaning customer contact databases before importing them into another system.

### CRM Data

Standardizing contact information exported from CRM systems.

### Excel Data Cleaning

Automating repetitive spreadsheet formatting tasks.

### Data Migration

Preparing contact data before migrating it between systems.

### Administrative Work

Reducing manual effort when processing large Excel contact lists.

### Quality Control

Maintaining consistent formatting across contact-number datasets.

---

# ⚡ Performance

The application uses asynchronous processing to help keep the WPF interface responsive while Excel files are being processed.

This is particularly useful when working with larger workbooks containing multiple worksheets.

Processing performance depends on:

* Workbook size
* Number of worksheets
* Number of rows
* Number of contact columns
* Computer hardware

---

# 🔐 Privacy & Security

The application is designed to process Excel files locally on the Windows computer.

No web server is required for the core processing workflow.

The application's main workflow is:

```text
Local Excel File
      ↓
Local Processing
      ↓
Local Output File
```

Users should always ensure that the computer and output location are authorized to handle any confidential or sensitive information contained in their Excel files.

---

# ⚠️ Important Notes

* Only `.xlsx` files are currently supported.
* The first row of each worksheet is treated as the header row.
* Contact columns are detected automatically.
* Worksheets without recognized contact columns remain unchanged.
* The original input workbook is not directly overwritten during normal processing.
* Processing is performed locally.
* Microsoft Excel does not need to be open while processing.
* Microsoft Excel does not need to be installed for the application to process supported `.xlsx` files.
* Very large workbooks may require additional processing time and system memory.

---

# 🧹 Recommended Git Configuration

Build output folders should generally not be committed to the Git repository.

Recommended `.gitignore` entries:

```gitignore
bin/
obj/
.vs/
*.user
*.suo
```

This keeps generated build files out of source control.

---

# 🤝 Contributing

Contributions and improvements are welcome.

### 1. Fork the repository

Create your own fork of the project.

### 2. Create a feature branch

```bash
git checkout -b feature/your-feature
```

### 3. Make your changes

Implement and test your changes locally.

### 4. Commit your changes

```bash
git add .
git commit -m "Add your feature"
```

### 5. Push the branch

```bash
git push origin feature/your-feature
```

### 6. Create a Pull Request

Open a Pull Request from your branch to the main repository.

---

# 🐛 Reporting Issues

If you discover a bug, please create a GitHub Issue.

Include:

* Windows version
* Application version
* Description of the issue
* Steps to reproduce
* Expected behavior
* Actual behavior
* Relevant error messages

### Example

```text
Issue:
Contact column is not detected.

Steps:
1. Open the application.
2. Select the Excel workbook.
3. Click Process.
4. Contact column is not detected.

Expected:
Contact No_1 should be detected automatically.
```

> Please do not upload confidential, personal, or sensitive Excel files to public GitHub issues.

---

# 🔮 Future Enhancements

Potential improvements for future versions include:

* [ ] Support for `.xls` files
* [ ] Batch Excel processing
* [ ] Drag-and-drop file selection
* [ ] Country-specific phone-number formatting
* [ ] Configurable formatting rules
* [ ] Custom contact-column mapping
* [ ] Duplicate contact detection
* [ ] Invalid-number validation
* [ ] Detailed processing statistics
* [ ] Exportable processing logs
* [ ] Custom output naming
* [ ] Advanced Excel data validation
* [ ] Improved large-file processing

---

# 📄 License

This project currently does not specify an open-source license.

If you plan to distribute this project as open-source software, add an appropriate license file such as:

```text
MIT License
```

or:

```text
Apache License 2.0
```

and update this section accordingly.

---

# 👨‍💻 Author

**Chinmayee**

---

# ⭐ Support

If you find this project useful, consider giving the repository a ⭐ on GitHub.

Your support helps encourage further development and improvements.

---

# 💙 Designed & Developed by Chinmayee

**Designed & Developed by Chinmayee**

---

### 📌 Project Summary

**Excel Contact Number Standardizer** is a Windows desktop utility developed using **C# and .NET 8 WPF** that automates the detection, cleaning, and standardization of contact numbers across Excel worksheets.

The application provides a simple and efficient workflow:

```text
📂 Select Excel File
        ↓
🔍 Detect Contact Columns
        ↓
🧹 Clean Contact Numbers
        ↓
☎️ Standardize Formatting
        ↓
📊 Process All Worksheets
        ↓
💾 Save Updated Excel File
```

**Built with:**

```text
C#
.NET 8
WPF
ClosedXML
Windows
```

---

<div align="center">

### 💙 Designed & Developed by Chinmayee

**Excel Contact Number Standardizer**

</div>
