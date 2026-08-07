import * as vscode from "vscode";
import * as fs from "fs";
import * as path from "path";

export function activate(context: vscode.ExtensionContext) {
  console.log('Extension "markdown-tables" is now active');

  const provider = new MarkdownTableProvider(context.extensionUri);

  const disposables = [
    vscode.commands.registerCommand("markdown-tables.createTable", () => {
      provider.createTable();
    }),
    vscode.commands.registerCommand("markdown-tables.editTable", (args) => {
      provider.editTable(args);
    }),
    vscode.commands.registerCommand("markdown-tables.prettifyTable", (args) => {
      provider.prettifyTable(args);
    }),
    vscode.commands.registerCommand("markdown-tables.shrinkTable", (args) => {
      provider.shrinkTable(args);
    }),
    vscode.commands.registerCommand("markdown-tables.smartSortTableAsc", (args) => {
      provider.sortTable(args, true, true);
    }),
    vscode.commands.registerCommand("markdown-tables.smartSortTableDesc", (args) => {
      provider.sortTable(args, false, true);
    }),
    vscode.commands.registerCommand("markdown-tables.sortTableAsc", (args) => {
      provider.sortTable(args, true);
    }),
    vscode.commands.registerCommand("markdown-tables.sortTableDesc", (args) => {
      provider.sortTable(args, false);
    }),
    vscode.languages.registerCodeLensProvider(
      ["markdown", "mdx"],
      new MarkdownTableCodeLensProvider()
    ),
  ];

  context.subscriptions.push(...disposables);
}

class MarkdownTableCodeLensProvider implements vscode.CodeLensProvider {
  provideCodeLenses(
    document: vscode.TextDocument,
    token: vscode.CancellationToken
  ): vscode.CodeLens[] | Thenable<vscode.CodeLens[]> {
    const codeLenses: vscode.CodeLens[] = [];
    const lineCount = document.lineCount;

    for (let i = 0; i < lineCount; i++) {
      let line = document.lineAt(i).text;

      if (this.isTableRow(line)) {
        const tableStart = this.findTableStart(document, i);
        if (tableStart === -1) {
          return codeLenses;
        }
        const tableEnd = this.findTableEnd(document, tableStart);
        if (tableEnd === -1) {
          return codeLenses;
        }

        const range = new vscode.Range(tableStart, 0, tableStart, 0);

        const editCommand: vscode.Command = {
          title: "Edit",
          command: "markdown-tables.editTable",
          arguments: [
            {
              document: document,
              startLine: tableStart,
              endLine: tableEnd,
            },
          ],
        };
        codeLenses.push(new vscode.CodeLens(range, editCommand));

        const prettifyCommand: vscode.Command = {
          title: "Prettify",
          command: "markdown-tables.prettifyTable",
          arguments: [
            {
              document: document,
              startLine: tableStart,
              endLine: tableEnd,
            },
          ],
        };
        codeLenses.push(new vscode.CodeLens(range, prettifyCommand));

        const shrinkCommand: vscode.Command = {
          title: "Shrink",
          command: "markdown-tables.shrinkTable",
          arguments: [
            {
              document: document,
              startLine: tableStart,
              endLine: tableEnd,
            },
          ],
        };
        codeLenses.push(new vscode.CodeLens(range, shrinkCommand));

        const smartSortAscCommand: vscode.Command = {
          title: "Smart Sort (A-Z)",
          command: "markdown-tables.smartSortTableAsc",
          arguments: [
            {
              document: document,
              startLine: tableStart,
              endLine: tableEnd,
            },
          ],
        };
        codeLenses.push(new vscode.CodeLens(range, smartSortAscCommand));

        const smartSortDescCommand: vscode.Command = {
          title: "Smart Sort (Z-A)",
          command: "markdown-tables.smartSortTableDesc",
          arguments: [
            {
              document: document,
              startLine: tableStart,
              endLine: tableEnd,
            },
          ],
        };
        codeLenses.push(new vscode.CodeLens(range, smartSortDescCommand));

        const sortAscCommand: vscode.Command = {
          title: "Sort (A-Z)",
          command: "markdown-tables.sortTableAsc",
          arguments: [
            {
              document: document,
              startLine: tableStart,
              endLine: tableEnd,
            },
          ],
        };
        codeLenses.push(new vscode.CodeLens(range, sortAscCommand));

        const sortDescCommand: vscode.Command = {
          title: "Sort (Z-A)",
          command: "markdown-tables.sortTableDesc",
          arguments: [
            {
              document: document,
              startLine: tableStart,
              endLine: tableEnd,
            },
          ],
        };
        codeLenses.push(new vscode.CodeLens(range, sortDescCommand));

        i = tableEnd;
      }
    }

    return codeLenses;
  }

  private isTableRow(line: string): boolean {
    const trimmed = line.trim();
    return trimmed.startsWith("|") && trimmed.length > 2;
  }

  private findTableStart(document: vscode.TextDocument, currentLine: number): number {
    for (let i = currentLine; i >= 0; i--) {
      if (!this.isTableRow(document.lineAt(i).text)) {
        return i + 1;
      }
    }
    return 0;
  }

  private findTableEnd(document: vscode.TextDocument, currentLine: number): number {
    for (let i = currentLine; i < document.lineCount; i++) {
      if (!this.isTableRow(document.lineAt(i).text)) {
        return i - 1;
      }
    }
    return document.lineCount - 1;
  }
}

class MarkdownTableProvider {
  public static currentPanel: MarkdownTableProvider | undefined;
  private readonly _extensionUri: vscode.Uri;
  private _panel: vscode.WebviewPanel | undefined;
  private columnAlignments: string[] = [];

  constructor(extensionUri: vscode.Uri) {
    this._extensionUri = extensionUri;
  }

  public editTable(args: any) {
    const { document, startLine, endLine } = args;
    const tableText = this.extractTableText(document, startLine, endLine);
    const tableData = this.parseMarkdownTable(tableText);

    if (this._panel) {
      this._panel.dispose();
    }

    this._panel = vscode.window.createWebviewPanel(
      "markdownTableEditor",
      "Edit Markdown Table",
      vscode.ViewColumn.Beside,
      {
        enableScripts: true,
        retainContextWhenHidden: true,
      }
    );

    this._panel.webview.html = this.getWebviewContent(tableData);

    this._panel.webview.onDidReceiveMessage((message) => {
      switch (message.command) {
        case "save":
          this.saveTable(document, startLine, endLine, message.data);
          this._panel?.dispose();
          break;
        case "cancel":
          this._panel?.dispose();
          break;
      }
    });
  }

  public createTable() {
    const activeEditor = vscode.window.activeTextEditor;
    if (!activeEditor) {
      vscode.window.showErrorMessage("No active editor found");
      return;
    }

    const document = activeEditor.document;
    if (!["markdown", "mdx"].includes(document.languageId)) {
      vscode.window.showErrorMessage(
        "This command only works in Markdown files"
      );
      return;
    }

    const defaultTableData = [
      ["", "", ""],
      ["", "", ""],
    ];

    if (this._panel) {
      this._panel.dispose();
    }

    this._panel = vscode.window.createWebviewPanel(
      "markdownTableEditor",
      "Create Markdown Table",
      vscode.ViewColumn.Beside,
      {
        enableScripts: true,
        retainContextWhenHidden: true,
      }
    );

    this._panel.webview.html = this.getWebviewContent(defaultTableData);

    this._panel.webview.onDidReceiveMessage((message) => {
      switch (message.command) {
        case "save":
          this.insertNewTable(activeEditor, message.data);
          this._panel?.dispose();
          break;
        case "cancel":
          this._panel?.dispose();
          break;
      }
    });
  }

  public prettifyTable(args: any) {
    const { document, startLine, endLine } = args;
    const tableText = this.extractTableText(document, startLine, endLine);
    const tableData = this.parseMarkdownTable(tableText);

    if (tableData.length === 0) {
      return;
    }

    this.saveTable(document, startLine, endLine, tableData);
  }

  public shrinkTable(args: any) {
    const { document, startLine, endLine } = args;
    const tableText = this.extractTableText(document, startLine, endLine);
    const tableData = this.parseMarkdownTable(tableText);

    if (tableData.length === 0) {
      return;
    }

    const trimmedData = this.trimEmptyTrailingColumns(tableData);
    const markdownTable = this.generateShrinkMarkdownTable(trimmedData);

    const edit = new vscode.WorkspaceEdit();
    const range = new vscode.Range(startLine, 0, endLine + 1, 0);
    edit.replace(document.uri, range, markdownTable + "\n");

    vscode.workspace.applyEdit(edit);
  }

  public sortTable(args: any, ascending: boolean, smart: boolean = false) {
    const { document, startLine, endLine } = args;
    const tableText = this.extractTableText(document, startLine, endLine);
    const tableData = this.parseMarkdownTable(tableText);

    if (tableData.length <= 1) {
      vscode.window.showInformationMessage("Table has no data rows to sort");
      return;
    }

    const headerRow = tableData[0];
    const dataRows = tableData.slice(1);

    if (smart) {
      const collator = new Intl.Collator("und", { sensitivity: "base", numeric: true });
      dataRows.sort((a, b) => {
        const aCells = a.map(cell => this.stripForSorting((cell || "").trim().toLowerCase()));
        const bCells = b.map(cell => this.stripForSorting((cell || "").trim().toLowerCase()));
        const len = Math.min(aCells.length, bCells.length);
        for (let i = 0; i < len; i++) {
          const cmp = collator.compare(aCells[i], bCells[i]);
          if (cmp !== 0) {
            return ascending ? cmp : -cmp;
          }
        }
        return ascending ? aCells.length - bCells.length : bCells.length - aCells.length;
      });
      this.saveTable(document, startLine, endLine, [headerRow, ...dataRows]);
      return;
    }

    const numColumns = headerRow.length;

    const columns: string[][] = [];
    for (let colIndex = 0; colIndex < numColumns; colIndex++) {
      const column: string[] = [];
      for (const row of dataRows) {
        if (row && row.length > colIndex) {
          const cell = row[colIndex] || "";
          if (cell.trim() !== "") {
            column.push(cell);
          }
        }
      }

      column.sort((a, b) => {
        const aValue = (a || "").trim().toLowerCase();
        const bValue = (b || "").trim().toLowerCase();

        if (ascending) {
          return aValue.localeCompare(bValue);
        } else {
          return bValue.localeCompare(aValue);
        }
      });

      columns.push(column);
    }

    const maxColumnLength = Math.max(...columns.map(col => col.length), 0);

    const sortedDataRows: string[][] = [];
    for (let rowIndex = 0; rowIndex < maxColumnLength; rowIndex++) {
      const row: string[] = [];
      for (let colIndex = 0; colIndex < numColumns; colIndex++) {
        if (rowIndex < columns[colIndex].length) {
          row.push(columns[colIndex][rowIndex]);
        } else {
          row.push("");
        }
      }
      sortedDataRows.push(row);
    }

    const sortedTableData = [headerRow, ...sortedDataRows];
    this.saveTable(document, startLine, endLine, sortedTableData);
  }

  private extractTableText(
    document: vscode.TextDocument,
    startLine: number,
    endLine: number
  ): string {
    const lines: string[] = [];
    for (let i = startLine; i <= endLine; i++) {
      lines.push(document.lineAt(i).text);
    }
    return lines.join("\n");
  }

  private parseMarkdownTable(tableText: string): string[][] {
    const lines = tableText.split("\n").filter((line) => line.trim());
    const rows: string[][] = [];

    this.columnAlignments = [];

    // Pre-compile regex for better performance in loops
    const regEscapedBackslash = /\\\\/g;
    const regEscapedPipe = /\\\|/g;
    const regPipeMatch = /\|/g;
    const regBackslashMatch = /\\/g;

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i].trim();

      if (i === 1 && this.isSeparatorRow(line)) {
        this.columnAlignments = this.parseSeparatorAlignments(line);
        continue;
      }

      const ESCAPED_BACKSLASH = "\x01";
      const ESCAPED_PIPE = "\x00";

      const cells = line
        .replace(regEscapedBackslash, ESCAPED_BACKSLASH)
        .replace(regEscapedPipe, ESCAPED_PIPE)
        .split("|")
        .map((cell) => cell.trim()
          .replace(regPipeMatch, "|")
          .replace(regBackslashMatch, "\\"))
        .filter((cell, index, array) => {
          return (
            !(index === 0 && cell === "") &&
            !(index === array.length - 1 && cell === "")
          );
        });

      if (cells.length > 0) {
        const hasNonEmptyCell = cells.some((cell) => cell.trim() !== "");
        if (rows.length === 0) {
          rows.push(cells);
        } else if (hasNonEmptyCell) {
          rows.push(cells);
        }
      }
    }

    return rows;
  }

  private isSeparatorRow(line: string): boolean {
    return /^[\s\|:\-]+$/.test(line);
  }

  private parseSeparatorAlignments(line: string): string[] {
    const cells = line.split("|")
      .map(cell => cell.trim())
      .filter(cell => cell !== "");
    return cells.map(cell => {
      const startsColon = cell.startsWith(":");
      const endsColon = cell.endsWith(":");
      if (startsColon && endsColon) {
        return "center";
      } else if (endsColon) {
        return "right";
      }
      return "left";
    });
  }

  private escapeCell(text: string): string {
    return text.replace(/\\/g, "\\\\").replace(/\|/g, "\\|");
  }

  private stripForSorting(text: string): string {
    return text
      .replace(/<[^>]+>/g, "")
      .replace(/`([^`]*)`/g, "$1")
      .replace(/\*\*([^*]+)\*\*/g, "$1")
      .replace(/\*([^*]+)\*/g, "$1")
      .replace(/__([^_]+)__/g, "$1")
      .replace(/_([^_]+)_/g, "$1")
      .replace(/~~([^~]+)~~/g, "$1")
      .trim();
  }

  private trimEmptyTrailingColumns(tableData: string[][]): string[][] {
    if (tableData.length === 0)
      return tableData;

    let maxCols = Math.max(...tableData.map(row => row.length));
    while (maxCols > 1) {
      const allEmpty = tableData.every(row => {
        const cell = row[maxCols - 1] || "";
        return cell.trim() === "";
      });
      if (!allEmpty) {
        break;
      }
      tableData = tableData.map(row => row.slice(0, maxCols - 1));
      this.columnAlignments = this.columnAlignments.slice(0, maxCols - 1);
      maxCols--;
    }
    return tableData;
  }

  private saveTable(
    document: vscode.TextDocument,
    startLine: number,
    endLine: number,
    tableData: string[][]
  ) {
    const trimmedData = this.trimEmptyTrailingColumns(tableData);
    const markdownTable = this.generateMarkdownTable(trimmedData);

    const edit = new vscode.WorkspaceEdit();
    const range = new vscode.Range(startLine, 0, endLine + 1, 0);
    edit.replace(document.uri, range, markdownTable + "\n");

    vscode.workspace.applyEdit(edit);
  }

  private insertNewTable(editor: vscode.TextEditor, tableData: string[][]) {
    const markdownTable = this.generateMarkdownTable(tableData);
    const position = editor.selection.active;

    const currentLine = editor.document.lineAt(position.line);
    const isLineEmpty = currentLine.text.trim() === "";

    let insertText = markdownTable;
    if (!isLineEmpty) {
      insertText = "\n\n" + markdownTable + "\n\n";
    } else {
      insertText = markdownTable + "\n\n";
    }

    editor.edit((editBuilder) => {
      if (isLineEmpty) {
        editBuilder.replace(
          new vscode.Range(
            position.line,
            0,
            position.line,
            currentLine.text.length
          ),
          insertText
        );
      } else {
        editBuilder.insert(position, insertText);
      }
    });
  }

  private generateMarkdownTable(data: string[][]): string {
    if (data.length === 0) {
      return "";
    }
    const maxCols = Math.max(...data.map((row) => row.length));

    // Optimization: Combined normalization, escaping and width calculation in one pass
    const escapedData: string[][] = [];
    const colWidths: number[] = new Array(maxCols).fill(0);

    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      const escapedRow: string[] = new Array(maxCols);

      for (let j = 0; j < maxCols; j++) {
        const cellValue = (row[j] || "").trim();
        const escapedCell = this.escapeCell(cellValue);
        escapedRow[j] = escapedCell;

        if (escapedCell.length > colWidths[j]) {
          colWidths[j] = escapedCell.length;
        }
      }
      escapedData.push(escapedRow);
    }

    const lines: string[] = [];

    for (let rowIndex = 0; rowIndex < escapedData.length; rowIndex++) {
      const row = escapedData[rowIndex];
      const paddedCells = row.map((cell, i) => cell.padEnd(colWidths[i]));
      lines.push(`| ${paddedCells.join(" | ")} |`);

      if (rowIndex === 0) {
        const separatorCells = colWidths.map((width, i) => {
          if (width <= 1) {
            return "-";
          }
          const alignment = this.columnAlignments[i] || "left";
          const pad = "-".repeat(width - 1);
          if (alignment === "center") {
            return `:${pad}:`;
          } else if (alignment === "right") {
            return `${pad}:`;
          }
          return `:${pad}`;
        });
        lines.push(`| ${separatorCells.join(" | ")} |`);
      }
    }

    return lines.join("\n");
  }

  private generateShrinkMarkdownTable(data: string[][]): string {
    if (data.length === 0) return "";

    const lines: string[] = [];

    for (let rowIndex = 0; rowIndex < data.length; rowIndex++) {
      const row = data[rowIndex];
      lines.push(`| ${row.map(cell => this.escapeCell(cell)).join(" | ")} |`);

      if (rowIndex === 0) {
        const separatorCells = row.map((_, i) => {
          const alignment = this.columnAlignments[i] || "left";
          if (alignment === "center") {
            return ":-:";
          } else if (alignment === "right") {
            return "-:";
          }
          return ":-";
        });
        lines.push(`| ${separatorCells.join(" | ")} |`);
      }
    }

    return lines.join("\n");
  }

  private _webviewTemplate: string | undefined;
  private getWebviewContent(tableData: string[][]): string {
    if (!this._webviewTemplate) {
      const templatePath = path.join(__dirname, "..", "src", "webview.html");
      this._webviewTemplate = fs.readFileSync(templatePath, "utf-8");
    }
    return this._webviewTemplate.replace("{{tableDataJson}}", JSON.stringify(tableData));
  }
}

export function deactivate() {}
