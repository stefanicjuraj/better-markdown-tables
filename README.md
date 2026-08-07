# Better Markdown Tables

An interactive editor for Markdown tables. The extension handles all the tedious aspects of markdown table formatting, letting you focus on your content rather than syntax.

- **Create New Tables**: Generate tables from scratch with customizable dimensions.
- **Visual Table Editor**: Edit tables in a user-friendly interface.
- **Row/Column Management**: Add, remove, and manipulate table structure.
- **Drag & Drop**: Reorder rows and columns with intuitive drag-and-drop.
- **Show duplicates**: Optional highlighting of duplicated cells in a column.

![Edit Markdown Table](assets/EditMarkdownTable.webp)

- **CodeLens Integration**: Quick `Edit`, `Prettify`, `Shrink`, `Smart Sort (A-Z)`, `Smart Sort (Z-A)`, `Sort (A-Z)`, and `Sort (Z-A)` buttons appear above existing tables.
- **Smart Formatting**: Automatically formats tables with proper alignment.
- **Quick Sort**: Sort table rows alphabetically (A-Z or Z-A) with one click.

![Code Lens](assets/CodeLens.webp)

## Usage

### Creating a New Table

1. Open a Markdown (`.md`) or MDX (`.mdx`) file.
2. Position your cursor where you want to add the table.
3. Command Palette: `Ctrl+Shift+P` → `Markdown Tables: Create Table`.

### Editing Existing Tables

1. Navigate to any markdown table in your file.
2. Click the `Edit` button that appears above the table.
3. The interactive editor will open with your table data.

### Sorting Tables

1. Navigate to any markdown table in your file.
2. Click the `Smart Sort (A-Z)`/`Smart Sort (Z-A)` button to sort using lexicographic order in ascending or descending order.
3. `Smart Sort` sorts lexicographically by all columns, moving entire rows as complete units.
4. `Sort` moves individual cells independently per column, sorting each column in alphabetical order without preserving row associations.

## Installation

- [VS Code Marketplace](https://marketplace.visualstudio.com/items?itemName=jurajstefanic.better-markdown-tables)
