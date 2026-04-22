# VBA Excel Applications

## Overview

This repository contains VBA-based Excel applications and reusable utility modules for financial management and logistics operations.

### Applications

**Personal Finance Manager** (`src/app_finanzas_personales/`)
- Income and expense tracking with categorization
- Accounts payable and receivable management
- Bank statement import functionality
- Transfer recording between accounts
- Multi-currency support with exchange rates
- Cost center allocation

**Shipments Manager** (`src/app_shipments/`)
- Shipment manifest generation
- Logistics tracking and reporting
- Container load management

### Utility Modules

The `src/` directory contains reusable VBA modules:

- `arrays_and_ranges.bas` - Array manipulation and range operations
- `Formatting.bas` - Cell and worksheet formatting utilities
- `reporting.bas` - Report generation helpers
- `utilities.bas` - General-purpose utility functions
- `testing.bas` - Testing and debugging tools
- `Menu.bas` - Custom menu and ribbon integration
- `ComboBox_utilities.bas` - ComboBox population and management
- `VBA_Reference_Guide.bas` - VBA patterns and best practices reference

## Getting Started

### Prerequisites

- Microsoft Excel 2016 or later (with VBA support)
- Windows OS (for xlwings integration)
- Python 3.11+ (optional, for xlwings features)

### Installation

1. Clone this repository
2. Open the Excel file (`src/dev.xlsm`) in Excel
3. Enable macros when prompted
4. For Python integration:
   ```bash
   pip install -r src/requirements.txt
   ```

### Python Integration (xlwings)

This project uses xlwings for Python-Excel integration:

- **Documentation**: See `xlwings_tutorial.md` for detailed usage
- **DLL Files**: `xlwings32-0.33.15.dll` and `xlwings64-0.33.15.dll` included
- **Configuration**: Virtual environment configured in `pyvenv.cfg`

To activate the Python environment:
```bash
Scripts\activate
```

## Project Structure

```
├── src/
│   ├── app_finanzas_personales/    # Personal finance application
│   ├── app_shipments/              # Shipments application
│   ├── *.bas                       # Utility modules
│   ├── *.cls                       # Class modules
│   └── dev.xlsm                    # Development workbook
├── Scripts/                        # Python virtual environment
├── Lib/                           # Python libraries
└── *.md                           # Documentation
```

## Development

### VBA Development

- **Reference Guide**: See `src/VBA_Reference_Guide.bas` for VBA patterns and tips
- **Debugging**: Use F8 for step-through debugging, or CTRL+F8 for breakpoints
- **Immediate Window**: Test functions with `?functionname(params)` or `Call subroutine`

### Code Organization

- **UserForms**: Located in `app_*` directories with `.frm` and `.frx` files
- **Modules**: Standalone `.bas` files for reusable code
- **Class Modules**: `.cls` files for object-oriented components
- **Workbook Events**: `ThisWorkbook.cls` for workbook-level events

### Excel Documentation

- `Excel.md` - Excel-specific notes and formulas
- `xlwings_tutorial.md` - Python-Excel integration guide

## Contributing

When adding new functionality:

1. Place reusable code in appropriate utility modules
2. Keep application-specific code in respective `app_*` directories
3. Document complex functions with comments
4. Update this README if adding new applications or major features

## License

[Add your license information here]

## Personal Macro Workbook

Global macros are stored in:
```
C:\Users\[username]\AppData\Roaming\Microsoft\Excel\XLSTART\PERSONAL.XLSB
```

## Notes

- This project uses a Python virtual environment for xlwings integration
- VBA code is exported to `.bas`, `.cls`, and `.frm` files for version control
- The development workbook (`dev.xlsm`) contains all modules and forms
