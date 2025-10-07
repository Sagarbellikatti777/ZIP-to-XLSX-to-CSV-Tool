import React, { useState, useRef } from "react";
import JSZip from "jszip";
import * as XLSX from "xlsx";
import streamSaver from "streamsaver";

/**
 * ZIP -> XLSX (extract)  AND  ZIP(of XLSX) -> merged CSV (streamed)
 *
 * Single-file React component. Drop-in replacement for the original file you provided.
 */

export default function App() {
  // UI / progress state
  const [mode, setMode] = useState("extract"); // "extract" | "merge"
  const [status, setStatus] = useState("Idle");
  const [currentFile, setCurrentFile] = useState("");
  const [currentSheet, setCurrentSheet] = useState("");
  const [rowsProcessed, setRowsProcessed] = useState(0);
  const [xslxCount, setXslxCount] = useState(0);
  const [zipCount, setZipCount] = useState(0);

  // Streaming writer ref (used in merge stage)
  const writerRef = useRef(null);
  const useStreamSaverRef = useRef(true); // try streamSaver, fallback otherwise

  // Global header reference used to align columns across files
  const globalHeaderRef = useRef([]);

  // Fallback collector (if streamsaver not available): collect in chunks array
  const fallbackChunks = useRef([]);

  // ---------- UTILITIES ----------
  const sanitizeName = (name) =>
    name.replace(/[^a-z0-9._-]/gi, "_").slice(0, 200);

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  // ---------- STAGE 1: Extract many zips and create one zip of .xlsx files ----------
  const handleExtractZips = async (e) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;

    setStatus(`Starting extraction of ${files.length} zip(s)`);
    setZipCount(files.length);
    setXslxCount(0);

    const outZip = new JSZip();
    let addedCount = 0;

    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      setStatus(`Opening ${i + 1}/${files.length}: ${f.name}`);
      setCurrentFile(f.name);

      try {
        const zip = await JSZip.loadAsync(f);
        const names = Object.keys(zip.files);

        for (const entryName of names) {
          if (
            entryName.toLowerCase().endsWith(".xlsx") ||
            entryName.toLowerCase().endsWith(".xls")
          ) {
            setStatus(`Extracting ${entryName} from ${f.name}`);
            const data = await zip.file(entryName).async("arraybuffer");
            const safeName = `${sanitizeName(
              f.name.replace(/\.zip$/i, "")
            )}__${sanitizeName(entryName)}`;
            outZip.file(safeName, data);
            addedCount++;
            setXslxCount(addedCount);
            // small yield to keep UI responsive and give GC chance
            await sleep(10);
          }
        }
      } catch (err) {
        console.error("Error extracting zip:", f.name, err);
      }
      // small pause between large files
      await sleep(50);
    }

    setStatus("Packing all extracted .xlsx into one ZIP...");
    const blob = await outZip.generateAsync({ type: "blob" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "all_excels.zip";
    a.click();
    URL.revokeObjectURL(url);

    setStatus(`Done. Created all_excels.zip with ${addedCount} excel(s).`);
    setCurrentFile("");
  };

  // ---------- STAGE 2: Merge XLSX files (in a single zip) -> CSV ----------
  // Start csv streaming writer
  const startCsvWriter = (filename = "merged_data.csv") => {
    // reset fallback storage & writer
    fallbackChunks.current.length = 0;
    writerRef.current = null;
    useStreamSaverRef.current = true;

    try {
      // streamSaver returns a WritableStream (in modern browsers)
      const fileStream = streamSaver.createWriteStream(filename);
      const writer = fileStream.getWriter();
      writerRef.current = writer;
      useStreamSaverRef.current = true;
      return writer;
    } catch (err) {
      // streamSaver might fail (older browsers) -> fallback
      console.warn("streamSaver not available or failed, falling back to in-memory", err);
      writerRef.current = null;
      useStreamSaverRef.current = false;
      return null;
    }
  };

  const writeCsvChunk = async (text) => {
    if (useStreamSaverRef.current && writerRef.current) {
      const encoder = new TextEncoder();
      // write accepts Uint8Array
      await writerRef.current.write(encoder.encode(text));
    } else {
      // fallback: store small chunks to array (warning: large memory usage)
      fallbackChunks.current.push(text);
      // yield so we don't block the UI thread too hard
      await sleep(1);
    }
  };

  const closeCsvWriter = async (filename = "merged_data.csv") => {
    if (useStreamSaverRef.current && writerRef.current) {
      try {
        await writerRef.current.close();
      } catch (err) {
        console.warn("Error closing writer:", err);
      }
      writerRef.current = null;
    } else {
      // fallback: create blob and trigger download
      const blob = new Blob(fallbackChunks.current, {
        type: "text/csv;charset=utf-8;",
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = filename;
      a.click();
      URL.revokeObjectURL(url);
      // clear fallback storage
      fallbackChunks.current.length = 0;
    }
  };

  // Normalize a header cell: trim, toLowerCase, replace spaces to underscores
  const normalizeHeaderCell = (v) =>
    String(v || "").trim().toLowerCase().replace(/\s+/g, "_");

  // Read a sheet in safe chunks and push CSV rows to writer with consistent columns
  const processSheetChunked = async (sheet, fileLabel, isFirstFile, globalHeaderRefLocal) => {
    // If sheet is empty, nothing to do
    if (!sheet || !sheet["!ref"]) return { rows: 0, headerWritten: false };

    // Convert sheet to array-of-arrays with default value for empty cells
    // header:1 => returns rows as arrays; defval: "" ensures empty cells not undefined
    const sheetData = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });

    if (!sheetData || sheetData.length === 0) return { rows: 0, headerWritten: false };

    // First row is considered header row for alignment purposes
    const rawHeaderRow = sheetData[0].map((h) => (h === undefined ? "" : h));
    const sheetHeader = rawHeaderRow.map((h) => normalizeHeaderCell(h));

    // If this is the very first file/sheet processed and we don't yet have a global header,
    // set it now and write it out as the CSV header.
    if (isFirstFile && globalHeaderRefLocal.current.length === 0) {
      // Use the sheetHeader as the global header
      globalHeaderRefLocal.current = sheetHeader.slice();
      // Write header row (original header labels but normalized for safety)
      // Use normalized header as CSV header because we aligned to normalized keys
      await writeCsvChunk(globalHeaderRefLocal.current.join(",") + "\n");
    }

    // If global header is still empty (somehow the first sheet had no header), create one
    if (globalHeaderRefLocal.current.length === 0) {
      // fallback: use sheetHeader even if not firstFile
      globalHeaderRefLocal.current = sheetHeader.slice();
      await writeCsvChunk(globalHeaderRefLocal.current.join(",") + "\n");
    }

    // Create a map from normalized header name -> column index for this sheet
    const colIndexMap = {};
    sheetHeader.forEach((h, i) => {
      // only map non-empty header names
      if (h !== "") colIndexMap[h] = i;
    });

    // For each data row (skip header row index 0), process in chunks for memory & responsiveness
    const chunkSize = 2000; // rows per chunk; reduce if you have memory issues
    let totalRows = 0;

    for (let r = 1; r < sheetData.length; r += chunkSize) {
      const subChunk = sheetData.slice(r, r + chunkSize);

      const csvLines = subChunk.map((rowArr) => {
        // Align the row to the global header order
        const alignedRow = globalHeaderRefLocal.current.map((colName) => {
          // determine column index in this sheet corresponding to desired colName
          const idx = colIndexMap[colName];
          let cell = idx !== undefined ? rowArr[idx] : "";
          // Normalize cell to string (XLSX may produce numbers or dates)
          if (cell === null || cell === undefined) cell = "";
          // Convert objects/dates to string
          if (typeof cell === "object") {
            // For safety: convert to string
            try {
              cell = String(cell);
            } catch {
              cell = "";
            }
          }
          // Escape quotes by doubling them
          if (typeof cell === "string") {
            const containsQuote = cell.includes('"');
            const containsCommaNL = cell.includes(",") || cell.includes("\n") || cell.includes("\r");
            if (containsQuote) cell = cell.replace(/"/g, '""');
            if (containsCommaNL || containsQuote) cell = `"${cell}"`;
          }
          return cell;
        });

        return alignedRow.join(",");
      });

      await writeCsvChunk(csvLines.join("\n") + "\n");

      totalRows += subChunk.length;
      setRowsProcessed((prev) => prev + subChunk.length);
      setStatus(`Merging ${fileLabel} — rows written: ${rowsProcessed + totalRows}`);
      // tiny pause for UI responsiveness
      await sleep(10);
    }

    return { rows: totalRows, headerWritten: true };
  };

  // The main merge handler that takes a zip file of many .xlsx and merges them
  const handleMergeZip = async (e) => {
    const file = (e.target.files || [])[0];
    if (!file) return;

    setStatus("Loading zip...");
    setRowsProcessed(0);
    setCurrentFile("");
    setCurrentSheet("");
    setXslxCount(0);

    // reset global header before starting
    globalHeaderRef.current = [];

    // try to start streamsaver writer
    startCsvWriter("merged_data.csv");

    try {
      const zip = await JSZip.loadAsync(file);
      const entries = Object.keys(zip.files).filter((n) =>
        n.toLowerCase().endsWith(".xlsx") || n.toLowerCase().endsWith(".xls")
      );
      setStatus(`Found ${entries.length} excel(s). Starting merge...`);
      setXslxCount(entries.length);

      let isFirstFile = true;

      // iterate sequentially (preserves order)
      for (let i = 0; i < entries.length; i++) {
        const name = entries[i];
        if (!name) continue;

        setCurrentFile(name);
        setStatus(`Processing ${i + 1}/${entries.length} : ${name}`);

        // load file data (arraybuffer)
        let data;
        try {
          data = await zip.file(name).async("arraybuffer");
        } catch (err) {
          console.error("Failed to read entry", name, err);
          continue;
        }

        // read workbook synchronously (SheetJS loads into memory but we process one workbook at a time)
        const workbook = XLSX.read(data, { type: "array" });

        for (let s = 0; s < workbook.SheetNames.length; s++) {
          const sheetName = workbook.SheetNames[s];
          setCurrentSheet(sheetName);
          setStatus(`Processing sheet: ${sheetName} from ${name}`);
          const sheet = workbook.Sheets[sheetName];

          // Process chunked and stream out CSV rows for this sheet
          await processSheetChunked(sheet, name + ":" + sheetName, isFirstFile, globalHeaderRef);

          // Mark that the first file has been processed, so subsequent files will skip header write
          isFirstFile = false;
        }

        // small pause between files
        await sleep(20);
      }

      // Close CSV stream when finished (will trigger download or finalize the file)
      await closeCsvWriter("merged_data.csv");

      setStatus("Merge completed!");
      setCurrentFile("");
      setCurrentSheet("");
      // keep rowsProcessed count visible for a short while (optional)
    } catch (error) {
      console.error("Error merging zip", error);
      setStatus("Error processing the ZIP file");
    }
  };

  // Render the UI
  return (
    <div style={{ padding: "20px", fontFamily: "Arial, sans-serif", maxWidth: 900 }}>
      <h1>ZIP → XLSX → CSV (streaming)</h1>

      <div style={{ display: "flex", gap: 8, marginBottom: 12 }}>
        <button onClick={() => setMode("extract")} disabled={mode === "extract"}>
          Stage 1: Extract .xlsx from multiple ZIPs
        </button>
        <button onClick={() => setMode("merge")} disabled={mode === "merge"}>
          Stage 2: Merge .xlsx into single CSV
        </button>
      </div>

      <hr />

      {mode === "extract" && (
        <div>
          <h2>Extract XLSX from ZIPs</h2>
          <input type="file" accept=".zip" multiple onChange={handleExtractZips} />
          <p>Status: {status}</p>
          {currentFile && <p>Processing: {currentFile}</p>}
          <p>ZIPs: {zipCount} — XLSX found so far: {xslxCount}</p>
        </div>
      )}

      {mode === "merge" && (
        <div>
          <h2>Merge XLSX from ZIP</h2>
          <input type="file" accept=".zip" onChange={handleMergeZip} />
          <p>Status: {status}</p>
          {currentFile && <p>Current File: {currentFile}</p>}
          {currentSheet && <p>Current Sheet: {currentSheet}</p>}
          <p>Total Rows Processed: {rowsProcessed}</p>
          <p>Excel files to merge: {xslxCount}</p>
          <p style={{ color: "#666", fontSize: 13 }}>
            Notes: The first sheet's header (normalized) becomes the global CSV header. Subsequent sheets' rows are aligned to that header. If a sheet lacks some columns, blank cells will be inserted.
          </p>
        </div>
      )}
    </div>
  );
}
