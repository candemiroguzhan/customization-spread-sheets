# Excel Spreadsheet Customization (VBA)

<!-- Repo badges -->

<a href="https://github.com/candemiroguzhan/Excel-Spreadsheet-Customization/stargazers">
  <img src="https://img.shields.io/github/stars/candemiroguzhan/Excel-Spreadsheet-Customization" alt="Stars Badge"/>
</a>
<a href="https://github.com/candemiroguzhan/Excel-Spreadsheet-Customization/network/members">
  <img src="https://img.shields.io/github/forks/candemiroguzhan/Excel-Spreadsheet-Customization" alt="Forks Badge"/>
</a>
<a href="https://github.com/candemiroguzhan/Excel-Spreadsheet-Customization/issues">
  <img src="https://img.shields.io/github/issues/candemiroguzhan/Excel-Spreadsheet-Customization" alt="Issues Badge"/>
</a>
<a href="https://github.com/candemiroguzhan/Excel-Spreadsheet-Customization/blob/main/LICENSE">
  <img src="https://img.shields.io/badge/License-MIT-green.svg" alt="MIT License Badge"/>
</a>


> 📊 Automatically generate delivery documents and apply professional Excel formatting using VBA macros.

## 📌 Overview

This repository provides a **VBA-based Excel automation solution** designed to standardize and customize spreadsheets such as **delivery notes, reports, and operational documents**. The macros focus on professional layout, consistency, and efficiency, significantly reducing manual formatting effort and human error.

The project is especially useful for repetitive document generation workflows where layout quality and consistency are critical.

## ✨ Key Features

* 📐 Automatic cell merging for headers
* 🖋️ Professional font styling (size, weight)
* 🧱 Consistent border generation
* 📏 Automatic row height adjustment
* 📍 Alignment and centering utilities
* 🚚 Delivery document layout generation

## 🧰 Requirements

* Microsoft Excel **2007 or later**
* VBA enabled files (`.xlsm`)
* Macros enabled in Excel security settings

## 🚀 Getting Started

### Setup

1. Open Microsoft Excel
2. Press `Alt + F11` to open the **VBA Editor**
3. Create a new module
4. Copy & paste the content of `CustomizationofExcel.vb`

### Run the Macro

Execute the main macro:

```vb
Sub Customization()
    ' Excel customization logic
End Sub
```

## 🧩 Macro Behavior

The primary macro performs the following operations:

* **Cell Merging**: Merges header cells (e.g. `A1:L1`)
* **Text Styling**: Applies bold font with predefined size
* **Borders**: Adds medium continuous borders for a professional look
* **Row Height**: Automatically adjusts row height (e.g. `66.75 pt`)
* **Alignment**: Centers content vertically and horizontally

These steps ensure that generated spreadsheets follow a **clean, print-ready layout standard**.

## 📁 Project Structure

```
├── CustomizationofExcel.vb   # Main VBA macro logic
├── README.md                # Project documentation
├── LICENSE                  # MIT License
└── CONTRIBUTING.md          # Contribution guidelines
```

## 🛠️ Customization

You can easily adapt the macro to your needs by modifying:

* Font size and type
* Border thickness and style
* Merge ranges
* Target worksheet or cell ranges

This makes the project flexible for various reporting or documentation standards.

## 🤝 Contributing

Contributions are welcome and appreciated.

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/YourFeature`)
3. Commit your changes
4. Push to your branch
5. Open a Pull Request

## 📜 License

This project is licensed under the **MIT License**. See the [LICENSE](LICENSE) file for details.

## 👨‍💻 Author

**Oğuzhan CANDEMİR**
Geospatial Software Developer & Software Engineer
GitHub: [@candemiroguzhan](https://github.com/candemiroguzhan)

## 💬 Support

If you have questions, suggestions, or improvement ideas:

* Open an issue on GitHub
* Submit a pull request
* ⭐ Star the repository if you find it useful

---

