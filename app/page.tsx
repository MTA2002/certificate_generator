"use client";

import React, { useState } from "react";
import { PDFDocument, rgb, degrees, StandardFonts } from "pdf-lib";
import * as XLSX from "xlsx";
import JSZip from "jszip";
import { saveAs } from "file-saver";

// Strictly define the shape of your data
interface StudentData {
  "Candidate's Name": string;
  "Reg. No.": string;
  "Training Starting Date": string;
  "Training Finishing Date": string;
}

export default function Home() {
  const [excelData, setExcelData] = useState<StudentData[]>([]);
  const [isGenerating, setIsGenerating] = useState<boolean>(false);
  const [progress, setProgress] = useState<number>(0);

  // Handle Excel Upload strictly
  const handleExcelUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const data = await file.arrayBuffer();
    const workbook = XLSX.read(data, { type: "array" });

    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];

    const jsonData = XLSX.utils.sheet_to_json(worksheet, {
      raw: false,
    }) as Record<string, unknown>[];

    const normalizedData: StudentData[] = jsonData.map((row) => {
      const newRow: StudentData = {
        "Candidate's Name": "",
        "Reg. No.": "",
        "Training Starting Date": "",
        "Training Finishing Date": "",
      };

      for (const key in row) {
        const cellValue = String(row[key] ?? "").trim();
        const cleanKey = key
          .replace(/[\r\n]+/g, " ")
          .replace(/\s+/g, " ")
          .trim()
          .toLowerCase();

        if (cleanKey.includes("name") || cleanKey.includes("candidate")) {
          newRow["Candidate's Name"] = cellValue;
        } else if (cleanKey.includes("reg")) {
          newRow["Reg. No."] = cellValue;
        } else if (cleanKey.includes("starting")) {
          newRow["Training Starting Date"] = cellValue;
        } else if (cleanKey.includes("finishing")) {
          newRow["Training Finishing Date"] = cellValue;
        }
      }
      return newRow;
    });

    setExcelData(normalizedData);
  };

  const formatExcelDate = (dateStr: string): string => {
    if (!dateStr) return "";
    const parts = dateStr.split(/[\/\-]/);
    if (parts.length === 3) {
      let year = parts[2];
      if (year.length === 2) year = `20${year}`;
      return `${year}-${parseInt(parts[1], 10)}-${parseInt(parts[0], 10)}`;
    }
    return dateStr;
  };

  const getTodayFormatted = (): string => {
    const today = new Date();
    return today
      .toLocaleDateString("en-US", {
        month: "short",
        day: "numeric",
        year: "numeric",
      })
      .toUpperCase();
  };

  const generateCertificates = async () => {
    if (excelData.length === 0) return;
    setIsGenerating(true);
    setProgress(0);

    // =========================================================
    // 🛠️ SETTINGS: EXACT ALIGNMENT COORDINATES
    // =========================================================
    const COORDINATES = {
      nameYOffset: 205,
      startDate: { x: 330, y: 120 },
      finishDate: { x: 330, y: 105 },
      accreditation: { xOffset: 128, y: 49 },
      certNumber: { x: 154, y: 170 },
    };

    const textColor = rgb(0.133, 0.263, 0.412); // #22436B
    // =========================================================

    try {
      // 🚀 Automatically fetch the template from the public folder
      const templateResponse = await fetch("/template.pdf");
      if (!templateResponse.ok) {
        throw new Error("Could not find template.pdf in the public folder.");
      }
      const templateBytes = await templateResponse.arrayBuffer();

      const zip = new JSZip();
      const issueDate = getTodayFormatted();

      for (let i = 0; i < excelData.length; i++) {
        const student = excelData[i];
        const pdfDoc = await PDFDocument.load(templateBytes);

        const helveticaBold = await pdfDoc.embedFont(
          StandardFonts.HelveticaBold,
        );
        const helvetica = await pdfDoc.embedFont(StandardFonts.Helvetica);

        const pages = pdfDoc.getPages();
        const firstPage = pages[0];
        const { width, height } = firstPage.getSize();

        // --- 1. Draw Centered Name ---
        const studentName = student["Candidate's Name"] || "Unknown Student";
        const nameFontSize = 28;
        const textWidth = helveticaBold.widthOfTextAtSize(
          studentName,
          nameFontSize,
        );
        const nameX = width / 2 - textWidth / 2 + 20;
        const nameY = height - COORDINATES.nameYOffset;

        firstPage.drawText(studentName, {
          x: nameX,
          y: nameY,
          size: nameFontSize,
          font: helveticaBold,
          color: textColor,
        });

        // --- 1B. Draw Underline exactly matching text width ---
        firstPage.drawLine({
          start: { x: nameX, y: nameY - 4 },
          end: { x: nameX + textWidth, y: nameY - 4 },
          thickness: 2,
          color: textColor,
        });

        // --- 2. Draw Start Date ---
        const startDate = formatExcelDate(student["Training Starting Date"]);
        firstPage.drawText(startDate, {
          x: COORDINATES.startDate.x,
          y: COORDINATES.startDate.y,
          size: 10,
          font: helveticaBold,
          color: textColor,
        });

        // --- 3. Draw Finishing Date ---
        const finishDate = formatExcelDate(student["Training Finishing Date"]);
        firstPage.drawText(finishDate, {
          x: COORDINATES.finishDate.x,
          y: COORDINATES.finishDate.y,
          size: 10,
          font: helveticaBold,
          color: textColor,
        });

        // --- 4. Draw Accreditation Date ---
        firstPage.drawText(issueDate, {
          x: width - COORDINATES.accreditation.xOffset,
          y: COORDINATES.accreditation.y,
          size: 11,
          font: helvetica,
          color: textColor,
        });

        // --- 5. Draw Certificate Number (Rotated) ---
        firstPage.drawText(`Certificate No: ${student["Reg. No."]}`, {
          x: COORDINATES.certNumber.x,
          y: COORDINATES.certNumber.y,
          size: 20,
          font: helvetica,
          color: textColor,
          rotate: degrees(90),
        });

        const pdfBytes = await pdfDoc.save();
        const safeFileName = studentName.replace(/[^a-zA-Z0-9]/g, "_");
        zip.file(`${safeFileName}_Certificate.pdf`, pdfBytes);

        setProgress(Math.round(((i + 1) / excelData.length) * 100));
      }

      const zipBlob = await zip.generateAsync({ type: "blob" });
      saveAs(zipBlob, `Certificates_${issueDate.replace(/ /g, "_")}.zip`);
    } catch (error) {
      console.error("Error generating certificates:", error);
      alert(
        "An error occurred. Did you put 'template.pdf' in the public folder?",
      );
    }

    setIsGenerating(false);
  };

  return (
    <div className="min-h-screen bg-gray-50 py-12 px-4 sm:px-6 lg:px-8 font-sans text-gray-800">
      <div className="max-w-2xl mx-auto bg-white p-8 rounded-xl shadow-lg border border-gray-100">
        <h1 className="text-3xl font-bold text-center text-blue-900 mb-8">
          🎓 Bulk Certificate Generator
        </h1>

        <div className="mb-8 p-6 bg-blue-50 rounded-lg border border-blue-100">
          <h3 className="text-lg font-semibold text-blue-900 mb-2">
            Upload Student List (Excel)
          </h3>
          <p className="text-sm text-gray-600 mb-4">
            The background template is already loaded. Just upload your Excel
            file!
          </p>
          <input
            type="file"
            accept=".xlsx, .xls, .csv"
            onChange={handleExcelUpload}
            className="block w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded-md file:border-0 file:text-sm file:font-semibold file:bg-blue-600 file:text-white hover:file:bg-blue-700 cursor-pointer"
          />
          {excelData.length > 0 && (
            <div className="mt-3 text-sm font-medium text-green-600">
              ✅ Successfully loaded {excelData.length} students.
            </div>
          )}
        </div>

        <div className="text-center">
          <button
            onClick={generateCertificates}
            disabled={excelData.length === 0 || isGenerating}
            className={`w-full py-3 px-4 rounded-md text-white font-bold text-lg transition-all ${
              isGenerating || excelData.length === 0
                ? "bg-gray-400 cursor-not-allowed"
                : "bg-blue-600 hover:bg-blue-700 shadow-md"
            }`}
          >
            {isGenerating
              ? `Generating... ${progress}%`
              : "Generate & Download ZIP"}
          </button>

          {isGenerating && (
            <div className="w-full bg-gray-200 rounded-full h-2.5 mt-4">
              <div
                className="bg-blue-600 h-2.5 rounded-full transition-all duration-300"
                style={{ width: `${progress}%` }}
              ></div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
