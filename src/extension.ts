import * as vscode from "vscode";
import * as fs from "fs";
import * as path from "path";

export function activate(context: vscode.ExtensionContext) {
  console.log('Extension "markdown-tables" is now active');

  const provider = new MarkdownTableProvider(context.extensionUri);

  const disposables = [
    vscode.commands.registerCommand("markdown-tables.editTable", (args) => {
      provider.editTable(args);
    }),
    vscode.commands.registerCommand("markdown-tables.createTable", () => {
      provider.createTable();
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
    const text = document.getText();
    const lines = text.split("\n");

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];

      if (this.isTableRow(line)) {
        const tableStart = this.findTableStart(lines, i);
        const tableEnd = this.findTableEnd(lines, i);

        if (tableStart !== -1 && tableEnd !== -1) {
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
    }

    return codeLenses;
  }

  private isTableRow(line: string): boolean {
    const trimmed = line.trim();
    return trimmed.includes("|") && trimmed.length > 2;
  }

  private findTableStart(lines: string[], currentLine: number): number {
    for (let i = currentLine; i >= 0; i--) {
      if (!this.isTableRow(lines[i])) {
        return i + 1;
      }
    }
    return 0;
  }

  private findTableEnd(lines: string[], currentLine: number): number {
    for (let i = currentLine; i < lines.length; i++) {
      if (!this.isTableRow(lines[i])) {
        return i - 1;
      }
    }
    return lines.length - 1;
  }
}

class MarkdownTableProvider {
  public static currentPanel: MarkdownTableProvider | undefined;
  private readonly _extensionUri: vscode.Uri;
  private _panel: vscode.WebviewPanel | undefined;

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

  public sortTable(args: any, ascending: boolean) {
    const { document, startLine, endLine } = args;
    const tableText = this.extractTableText(document, startLine, endLine);
    const tableData = this.parseMarkdownTable(tableText);

    if (tableData.length <= 1) {
      vscode.window.showInformationMessage("Table has no data rows to sort");
      return;
    }

    const headerRow = tableData[0];
    const dataRows = tableData.slice(1);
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

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i].trim();

      if (i === 1 && this.isSeparatorRow(line)) {
        continue;
      }

      const cells = line
        .split("|")
        .map((cell) => cell.trim())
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

  private saveTable(
    document: vscode.TextDocument,
    startLine: number,
    endLine: number,
    tableData: string[][]
  ) {
    const markdownTable = this.generateMarkdownTable(tableData);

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
    if (data.length === 0) return "";

    const maxCols = Math.max(...data.map((row) => row.length));

    const normalizedData = data.map((row) => {
      const normalizedRow = [...row];
      while (normalizedRow.length < maxCols) {
        normalizedRow.push("");
      }
      return normalizedRow;
    });

    const colWidths = new Array(maxCols).fill(0);
    for (const row of normalizedData) {
      for (let i = 0; i < row.length; i++) {
        colWidths[i] = Math.max(colWidths[i], row[i].length);
      }
    }

    const lines: string[] = [];

    for (let rowIndex = 0; rowIndex < normalizedData.length; rowIndex++) {
      const row = normalizedData[rowIndex];
      const paddedCells = row.map((cell, i) => cell.padEnd(colWidths[i]));
      lines.push(`| ${paddedCells.join(" | ")} |`);

      if (rowIndex === 0) {
        const separatorCells = colWidths.map((width) => "-".repeat(width));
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
