"use client";

import React, { useState } from "react";
import { read, utils, type WorkBook, type WorkSheet } from "xlsx";
import { incrementValue } from "../utlis/increment";
import ExcelJS from "exceljs";
import { faker } from "@faker-js/faker";

type ColumnConfig = {
  value: string;
  method:
    | "blank"
    | "number"
    | "increment"
    | "incrementList"
    | "replicate"
    | "randomName";
  dataType: "text" | "number" | "date" | "email";
};

function Dummy() {
  const [file, setFile] = useState<File | null>(null);
  const [headerStart, setHeaderStart] = useState<number>(1);
  const [headers, setHeaders] = useState<string[]>([]);
  const [rowCount, setRowCount] = useState<number>(1);
  const [isGenerating, setIsGenerating] = useState(false);
  const [sheetNames, setSheetNames] = useState<string[]>([]);
  const [selectedSheetName, setSelectedSheetName] = useState("");
  const [dataType, setDataType] = useState<"number" | "text">("number");
  const [columnConfigs, setColumnConfigs] = useState<ColumnConfig[]>([]);

  const [workbook, setWorkbook] = useState<WorkBook | null>(null);
  const [worksheet, setWorksheet] = useState<WorkSheet | null>(null);
  const [originalRows, setOriginalRows] = useState<any[][]>([]);

  // Identify date-related headers
  const isDateColumn = (header: string) =>
    /date|birth|effective|expiry|expiration/i.test(header);

  // Load selected worksheet
  const LoadSheet = (wb: WorkBook, sheetName: string) => {
    const ws = wb.Sheets[sheetName];

    if (!ws) {
      alert("Worksheet not found.");
      return;
    }

    const rows = utils.sheet_to_json<any[]>(ws, {
      header: 1,
      defval: "",
    });

    const headerRow = rows[headerStart - 1];

    if (!headerRow) {
      alert("Header row not found.");
      return;
    }

    const extractedHeaders = headerRow.map((h: any) => String(h));
    const dataRows = rows.slice(headerStart);

    setSelectedSheetName(sheetName);
    setHeaders(extractedHeaders);
    setOriginalRows(dataRows);
    setWorksheet(ws);

    // Set initial values and select Blank for empty columns
    const configs = extractedHeaders.map((_, index) => {
      const columnValues = dataRows
        .map((row) => row[index])
        .filter(
          (value) => value !== "" && value !== null && value !== undefined,
        );

      const lastValue = columnValues.length
        ? String(columnValues[columnValues.length - 1])
        : "";

      return {
        value: lastValue,
        method: (lastValue === ""
          ? "blank"
          : "replicate") as ColumnConfig["method"],
        dataType: "text" as ColumnConfig["dataType"],
      };
    });

    setColumnConfigs(configs);
  };

  // Read Excel file
  const SubmitRead = (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();

    if (!file) {
      alert("Please select an Excel file.");
      return;
    }

    const reader = new FileReader();

    reader.onload = (event) => {
      const data = new Uint8Array(event.target?.result as ArrayBuffer);
      const wb = read(data, { type: "array" });

      if (wb.SheetNames.length === 0) {
        alert("No worksheets found.");
        return;
      }

      setWorkbook(wb);
      setSheetNames(wb.SheetNames);

      // Load first worksheet by default
      LoadSheet(wb, wb.SheetNames[0]);
    };

    reader.readAsArrayBuffer(file);
  };

  // Update individual column settings
  const UpdateColumnConfig = (
    index: number,
    field: keyof ColumnConfig,
    value: string,
  ) => {
    setColumnConfigs((previous) =>
      previous.map((config, i) =>
        i === index ? { ...config, [field]: value } : config,
      ),
    );
  };

  // Generate and download dummy data
  const CreateDownloadableDummyData = async (
    e: React.FormEvent<HTMLFormElement>,
  ) => {
    e.preventDefault();

    if (isGenerating) return;

    if (!file || headers.length === 0 || !selectedSheetName) {
      alert("Please upload an Excel file first.");
      return;
    }

    if (rowCount < 1 || !Number.isInteger(rowCount)) {
      alert("Please enter a valid number of rows.");
      return;
    }

    setIsGenerating(true);

    try {
      const excelWorkbook = new ExcelJS.Workbook();

      const fileBuffer = await file.arrayBuffer();
      await excelWorkbook.xlsx.load(fileBuffer);

      const excelWorksheet = excelWorkbook.getWorksheet(selectedSheetName);

      if (!excelWorksheet) {
        throw new Error("Worksheet not found.");
      }

      const firstDataRow = headerStart + 1;
      const originalLastRow = excelWorksheet.rowCount;
      const templateRow = excelWorksheet.getRow(firstDataRow);

      // Detect original column types BEFORE clearing existing values.
      // Check all original data rows, not just the first row.
      const columnTypes = headers.map((header, index) => {
        const cell = templateRow.getCell(index + 1);
        const numFmt = cell.numFmt || "";

        const dateColumn = isDateColumn(header);
        const hasDateFormat = /[dmy]/i.test(numFmt);

        const originalValues = originalRows
          .map((row) => row[index])
          .filter(
            (value) => value !== "" && value !== null && value !== undefined,
          );

        const originallyNumeric = originalValues.some(
          (value) => typeof value === "number" || value instanceof Date,
        );

        return {
          isNumeric: originallyNumeric || dateColumn || hasDateFormat,
          isDate: dateColumn || hasDateFormat,
          originalNumFmt: numFmt,
        };
      });

      const generatedRows: any[][] = [];

      // Generate data
      for (let rowIndex = 0; rowIndex < rowCount; rowIndex++) {
        const newRow = headers.map((_, columnIndex) => {
          const config = columnConfigs[columnIndex];

          if (!config) return "";

          let value: any;

          switch (config.method) {
            case "blank":
              value = null;
              break;

            case "number": {
              const existingValues = originalRows
                .map((row) => row[columnIndex])
                .filter(
                  (value) =>
                    value !== "" && value !== null && value !== undefined,
                );

              value =
                existingValues.length === 0
                  ? config.value
                  : existingValues[
                      Math.floor(Math.random() * existingValues.length)
                    ];

              break;
            }

            case "increment":
              value = incrementValue(config.value, rowIndex + 1);
              break;

            case "incrementList":
              value = config.value
                .split(",")
                .map((part) =>
                  incrementValue(part.trim(), rowIndex + 1),
                )
                .join(", ");
              break;

            case "replicate":
              value = config.value;
              break;

            case "randomName":
              value = faker.person.firstName();
              break;

            default:
              value = "";
          }

          // Convert values in numeric columns into actual numbers.
          const columnType = columnTypes[columnIndex];

          if (
            columnType?.isNumeric &&
            value !== "" &&
            value !== null &&
            value !== undefined
          ) {
            const numericValue = Number(value);

            if (Number.isFinite(numericValue)) {
              return numericValue;
            }
          }

          return value;
        });

        generatedRows.push(newRow);
      }

      // Clear existing data while retaining cell styles
      for (
        let rowIndex = firstDataRow;
        rowIndex <= originalLastRow;
        rowIndex++
      ) {
        const row = excelWorksheet.getRow(rowIndex);

        for (
          let colIndex = 1;
          colIndex <= excelWorksheet.columnCount;
          colIndex++
        ) {
          row.getCell(colIndex).value = null;
        }
      }

      // Insert generated data
      generatedRows.forEach((rowData, rowIndex) => {
        const excelRowNumber = firstDataRow + rowIndex;
        const targetRow = excelWorksheet.getRow(excelRowNumber);

        if (excelRowNumber > originalLastRow) {
          targetRow.height = templateRow.height;

          for (let colIndex = 1; colIndex <= headers.length; colIndex++) {
            const sourceCell = templateRow.getCell(colIndex);
            const targetCell = targetRow.getCell(colIndex);

            targetCell.style = structuredClone(sourceCell.style);
          }
        }

        rowData.forEach((value, columnIndex) => {
          const cell = targetRow.getCell(columnIndex + 1);
          const columnType = columnTypes[columnIndex];

          if (
            columnType?.isNumeric &&
            value !== "" &&
            value !== null &&
            value !== undefined &&
            Number.isFinite(Number(value))
          ) {
            // Save as actual Excel number
            cell.value = Number(value);

            // Preserve existing date formatting.
            if (
              columnType.isDate &&
              (!columnType.originalNumFmt ||
                columnType.originalNumFmt === "@" ||
                columnType.originalNumFmt === "General")
            ) {
              cell.numFmt = "mm/dd/yyyy";
            }
          } else {
            cell.value = value === "" ? null : value;
          }
        });

        targetRow.commit();
      });

      // Download generated workbook
      const outputBuffer = await excelWorkbook.xlsx.writeBuffer();

      const blob = new Blob([outputBuffer as BlobPart], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });

      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");

      link.href = url;
      link.download = `${file.name.replace(/\.xlsx$/i, "")}_dummy.xlsx`;

      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);

      setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (error) {
      console.error("Excel generation error:", error);
      alert("Failed to generate Excel file.");
    } finally {
      setIsGenerating(false);
    }
  };

  return (
    <div>
      {/* FILE SETUP */}
      <form
        onSubmit={SubmitRead}
        className="flex flex-col space-y-4 max-w-xl border-2 border-gray-300 rounded-md p-4"
      >
        <b>File Setup</b>
        <input
          type="file"
          accept=".xlsx"
          className="border border-gray-300 rounded-md p-2"
          onChange={(e) => {
            setFile(e.target.files?.[0] || null);
            setHeaders([]);
            setSheetNames([]);
            setSelectedSheetName("");
            setColumnConfigs([]);
            setOriginalRows([]);
            setWorkbook(null);
          }}
        />
        Header Start
        <input
          type="number"
          min="1"
          value={headerStart}
          onChange={(e) => setHeaderStart(Number(e.target.value))}
          className="border border-gray-300 rounded-md p-2"
          placeholder="Header Start Row"
        />
        {sheetNames.length > 0 && (
          <div className="flex flex-col space-y-2">
            <label htmlFor="sheet-select">Select Worksheet</label>

            <select
              id="sheet-select"
              value={selectedSheetName}
              onChange={(e) => {
                const sheetName = e.target.value;

                if (workbook) {
                  LoadSheet(workbook, sheetName);
                }
              }}
              className="border border-gray-300 rounded-md p-2"
            >
              {sheetNames.map((name) => (
                <option key={name} value={name}>
                  {name}
                </option>
              ))}
            </select>
          </div>
        )}
        <button type="submit" className="bg-blue-500 text-white rounded-md p-2">
          Upload
        </button>
      </form>

      {/* DUMMY DATA SETTINGS */}
      {headers.length > 0 && (
        <form
          onSubmit={CreateDownloadableDummyData}
          className="max-w-2xl w-full border-2 border-gray-300 rounded-md p-4 mt-4 flex flex-col space-y-4"
        >
          <b>Create Dummy Settings Preview</b>

          <div className="flex flex-col space-y-2">
            How Many Dummy Data Rows to Create
            <input
              type="number"
              min="1"
              value={rowCount}
              onChange={(e) => setRowCount(Number(e.target.value))}
              className="border border-gray-300 rounded-md p-2"
              placeholder="Number of Rows"
            />
          </div>

          {/* DYNAMIC COLUMN SETTINGS */}
          {/* DYNAMIC COLUMN SETTINGS */}
          {headers.map((header, index) => (
            <div
              key={index}
              className="grid grid-cols-4 gap-4 p-1 border-b-2 border-gray-200"
            >
              <label htmlFor={`header-${index}`}>
                {header || `Column ${index + 1}`}
              </label>

              <input
                id={`header-${index}`}
                name={header}
                type="text"
                value={columnConfigs[index]?.value || ""}
                onChange={(e) =>
                  UpdateColumnConfig(index, "value", e.target.value)
                }
                className="border p-1 border-gray-300 rounded-md"
                placeholder="Starting value"
              />

              <select
                value={columnConfigs[index]?.method ?? "blank"}
                onChange={(e) =>
                  UpdateColumnConfig(
                    index,
                    "method",
                    e.target.value as ColumnConfig["method"],
                  )
                }
                className="border p-1 border-gray-300 rounded-md"
              >
                <option value="blank">Blank</option>
                <option value="number">Randomize</option>
                <option value="increment">Increment</option>
                <option value="incrementList">Increment List (A, B)</option>
                <option value="replicate">Replicate</option>
                <option value="randomName">Random Name (Faker)</option>
              </select>

              <select
                value={columnConfigs[index]?.dataType ?? "text"}
                onChange={(e) =>
                  UpdateColumnConfig(
                    index,
                    "dataType",
                    e.target.value as ColumnConfig["dataType"],
                  )
                }
                className="border p-1 border-gray-300 rounded-md"
              >
                <option value="text">Text</option>
                <option value="number">Number</option>
                <option value="date">Date</option>
                <option value="email">Email</option>
              </select>
            </div>
          ))}

          <button
            type="submit"
            disabled={isGenerating}
            className={`mt-4 w-full rounded-md p-3 text-white font-medium flex items-center justify-center gap-2 transition-all duration-200 ${
              isGenerating
                ? "bg-green-400 cursor-not-allowed opacity-80"
                : "bg-green-600 hover:bg-green-700 active:scale-[0.99]"
            }`}
          >
            {isGenerating ? (
              <>
                <svg
                  className="animate-spin h-5 w-5"
                  xmlns="http://www.w3.org/2000/svg"
                  fill="none"
                  viewBox="0 0 24 24"
                >
                  <circle
                    className="opacity-25"
                    cx="12"
                    cy="12"
                    r="10"
                    stroke="currentColor"
                    strokeWidth="4"
                  />

                  <path
                    className="opacity-75"
                    fill="currentColor"
                    d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4z"
                  />
                </svg>
                Generating Excel File...
              </>
            ) : (
              <>
                <svg
                  className="h-5 w-5"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth="2"
                  viewBox="0 0 24 24"
                >
                  <path
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    d="M12 10v6m0 0l-3-3m3 3l3-3M4 16v3a1 1 0 001 1h14a1 1 0 001-1v-3"
                  />
                </svg>
                Create & Download Dummy Data
              </>
            )}
          </button>
        </form>
      )}
    </div>
  );
}

export default Dummy;
