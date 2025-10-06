import React, { useState, useRef } from "react";
import JSZip from "jszip";
import * as XLSX from "xlsx";
import streamSaver from "streamsaver";

/**
 * App: Two-stage tool
 * - Stage 1: Extract many ZIPs -> one ZIP containing all XLSX files
 * - Stage 2: Upload that ZIP -> merge all XLSX into single CSV (streaming, chunked)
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

  // ---------- UTILITIES ----------
  const sanitizeName = (name) =>
    name.replace(/[^a-z0-9.-]/gi, "").slice(0, 200);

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
          if (entryName.toLowerCase().endsWith(".xlsx") || entryName.toLowerCase().endsWith(".xls")) {
            setStatus(`Extracting ${entryName} from ${f.name}`);
            const data = await zip.file(entryName).async("arraybuffer");
            const safeName = `${sanitizeName(f.name.replace(/\.zip$/i, ""))}__${sanitizeName(entryName)}`;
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
    try {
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

  // Fallback collector (if streamsaver not available): collect in chunks array
  const fallbackChunks = [];

  const writeCsvChunk = async (text) => {
    if (useStreamSaverRef.current && writerRef.current) {
      const encoder = new TextEncoder();
      await writerRef.current.write(encoder.encode(text));
    } else {
      // fallback: store small chunks to array (warning: large memory usage)
      fallbackChunks.push(text);
      // yield
      await sleep(1);
    }
  };

  const closeCsvWriter = async () => {
    if (useStreamSaverRef.current && writerRef.current) {
      await writerRef.current.close();
      writerRef.current = null;
    } else {
      // fallback: create blob and trigger download
      const blob = new Blob(fallbackChunks, { type: "text/csv;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "merged_data.csv";
      a.click();
      URL.revokeObjectURL(url);
      // clear fallback storage
      fallbackChunks.length = 0;
    }
  };

  // Read a sheet in safe chunks and push CSV rows to writer
  const processSheetChunked = async (sheet, fileLabel, isFirstFile) => {
    if (!sheet || !sheet["!ref"]) return { rows: 0, headerWritten: false };

    const range = XLSX.utils.decode_range(sheet["!ref"]);
    const chunkSize = 5000; // tuneable
    let totalRows = 0;
    let headerWritten = false;

    for (let R = range.s.r; R <= range.e.r; R += chunkSize) {
      const subRange = {
        s: { c: range.s.c, r: R },
        e: { c: range.e.c, r: Math.min(R + chunkSize - 1, range.e.r) },
      };

      const partCsv = XLSX.utils.sheet_to_csv(sheet, { header: 1, range: subRange });
      // split into lines and remove empty trailing lines
      const lines = partCsv.split("\n").filter((ln) => ln.trim() !== "");
      if (!lines.length) {
        // nothing in this chunk
        continue;
      }

      // If not first file & this chunk contains header (first line) we should skip header
      // But simplest approach: if header was already written, skip first line of the very first chunk only
      const writeLines = [...lines];
      if (headerWritten) {
        // header already written previously in this sheet
      } else {
        if (isFirstFile) {
          // first file => we want the header from the very first sheet/chunk.
          headerWritten = true;
        } else {
          // not first file: skip the first line of this sheet's first chunk
          writeLines.shift();
        }
      }

      const chunkText = writeLines.map((ln) => ln + "\n").join("");
      await writeCsvChunk(chunkText);

      totalRows += writeLines.length;
      setRowsProcessed((r) => r + writeLines.length);
      setStatus(`Writing ${fileLabel} — total rows written: ${rowsProcessed + totalRows}`);
      // tiny pause to keep UI responsive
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

      // iterate sequentially
      for (let i = 0; i < entries.length; i++) {
        if (!entries[i]) continue;
        const name = entries[i];
        setCurrentFile(name);
        setStatus(`Processing ${i + 1}/${entries.length} : ${name}`);
        // load file data
        const data = await zip.file(name).async("arraybuffer");

        // read workbook synchronously (SheetJS loads into memory but we process one at a time)
        const workbook = XLSX.read(data, { type: "array" });

        for (let s = 0; s < workbook.SheetNames.length; s++) {
          const sheetName = workbook.SheetNames[s];
          setCurrentSheet(sheetName);
          setStatus(`Processing sheet: ${sheetName} from ${name}`);
          const sheet = workbook.Sheets[sheetName];

          // Process chunked and stream out CSV rows for this sheet
                    await processSheetChunked(sheet, name, isFirstFile);

          // Mark that the first file has been processed, so subsequent files will skip their headers
          isFirstFile = false;
        }
      }

      // Close CSV stream when finished
      await closeCsvWriter();

      setStatus("Merge completed!");
      setCurrentFile("");
      setCurrentSheet("");
      setRowsProcessed(0);
    } catch (error) {
      console.error("Error merging zip", error);
      setStatus("Error processing the ZIP file");
    }
  };

  // Render the UI
  return (
    <div style={{ padding: "20px", fontFamily: "Arial, sans-serif" }}>
      <h1>ZIP to XLSX to CSV Tool</h1>
      <div>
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
          <input
            type="file"
            accept=".zip"
            multiple
            onChange={handleExtractZips}
          />
          <p>Status: {status}</p>
          {currentFile && <p>Processing: {currentFile}</p>}
        </div>
      )}

      {mode === "merge" && (
        <div>
          <h2>Merge XLSX from ZIP</h2>
          <input
            type="file"
            accept=".zip"
            onChange={handleMergeZip}
          />
          <p>Status: {status}</p>
          {currentFile && <p>Current File: {currentFile}</p>}
          {currentSheet && <p>Current Sheet: {currentSheet}</p>}
          <p>Total Rows Processed: {rowsProcessed}</p>
        </div>
      )}
    </div>
  );
}
