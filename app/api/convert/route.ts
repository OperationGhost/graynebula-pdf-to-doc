import { buildDocx } from "@/lib/buildDocx";
import { extractPdf } from "@/lib/extractPdf";

// Accepts one PDF and returns its converted Word document.
export async function POST(request: Request) {
  const formData = await request.formData();
  const uploadedFile = formData.get("file");

  if (!(uploadedFile instanceof File)) {
    return Response.json(
      { error: "Choose a PDF file to convert." },
      { status: 400 },
    );
  }

  const pdfData = new Uint8Array(await uploadedFile.arrayBuffer());
  if (!hasPdfSignature(pdfData)) {
    return Response.json(
      { error: "The uploaded file is not a valid PDF." },
      { status: 400 },
    );
  }

  try {
    const pages = await extractPdf(pdfData);
    if (
      !pages.some(
        (page) =>
          page.textItems.length > 0 ||
          page.tables.some((table) =>
            table.cells.some((row) => row.some((cell) => cell.length > 0)),
          ),
      )
    ) {
      return Response.json(
        { error: "This PDF has no selectable text. Scanned PDFs are not supported." },
        { status: 400 },
      );
    }

    const docx = await buildDocx(pages);
    const fileName = getSafeFileName(uploadedFile.name);

    return new Response(new Uint8Array(docx), {
      headers: {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "Content-Disposition": `attachment; filename="${fileName}.docx"`,
        "X-Preview-Table-Offsets": JSON.stringify(
          pages.flatMap((page) =>
            page.tables.map((table) => table.xPositions[0]),
          ),
        ),
      },
    });
  } catch (error) {
    console.error("PDF conversion failed:", error);
    return Response.json(
      { error: "Unable to convert this PDF. Please check the file and try again." },
      { status: 500 },
    );
  }
}

// Checks the PDF header near the start of the uploaded file.
function hasPdfSignature(data: Uint8Array) {
  const header = new TextDecoder().decode(data.subarray(0, 1024));
  return header.includes("%PDF-");
}

// Removes characters that are unsafe to use in a download filename.
function getSafeFileName(fileName: string) {
  const baseName = fileName.replace(/\.pdf$/i, "");
  const safeName = baseName.replace(/[<>:"/\\|?*\u0000-\u001f]/g, "-").trim();

  return safeName || "converted";
}
