"use client";

import {
  useEffect,
  useRef,
  useState,
  type ChangeEvent,
  type FormEvent,
} from "react";

// Scales rendered Word pages to fit the preview pane without changing the DOCX.
function fitDocxPages(container: HTMLElement) {
  const wrapper = container.querySelector<HTMLElement>(".docx-wrapper");
  if (!wrapper) {
    return;
  }

  wrapper.style.width = "100%";
  wrapper.style.boxSizing = "border-box";
  wrapper.style.padding = "12px";
  wrapper.style.paddingBottom = "0";
  wrapper.style.alignItems = "center";

  const availableWidth = wrapper.clientWidth - 24;
  if (availableWidth <= 0) {
    return;
  }

  const pages = wrapper.querySelectorAll<HTMLElement>("section.docx");
  for (const page of pages) {
    page.style.zoom = "1";
    const pageWidth = page.offsetWidth;
    if (pageWidth > availableWidth) {
      page.style.zoom = String(availableWidth / pageWidth);
    }
  }
}

// Applies table offsets that the DOCX preview library does not render itself.
function applyPreviewTableOffsets(
  container: HTMLElement,
  offsets: number[],
) {
  const tables = container.querySelectorAll<HTMLTableElement>(
    "section.docx table",
  );
  if (tables.length !== offsets.length) {
    throw new Error("The document preview could not align its tables.");
  }

  tables.forEach((table, index) => {
    table.style.marginInlineStart = `${offsets[index]}pt`;
  });
}

// Reads and validates table offsets returned with the converted document.
function readPreviewTableOffsets(value: string | null) {
  if (value === null) {
    throw new Error("The converted document is missing preview layout data.");
  }

  let offsets: unknown;
  try {
    offsets = JSON.parse(value);
  } catch {
    throw new Error("The converted document has invalid preview layout data.");
  }

  if (
    !Array.isArray(offsets) ||
    !offsets.every(
      (offset) => typeof offset === "number" && Number.isFinite(offset),
    )
  ) {
    throw new Error("The converted document has invalid preview layout data.");
  }

  return offsets;
}

export default function Home() {
  const [file, setFile] = useState<File | null>(null);
  const [docxPreview, setDocxPreview] = useState<Blob | null>(null);
  const [downloadFileName, setDownloadFileName] = useState<string | null>(null);
  const [previewTableOffsets, setPreviewTableOffsets] = useState<number[]>([]);
  const [isConverting, setIsConverting] = useState(false);
  const [isPreviewing, setIsPreviewing] = useState(false);
  const [previewError, setPreviewError] = useState("");
  const [error, setError] = useState("");
  const previewContainer = useRef<HTMLDivElement>(null);

  // Renders the converted Word document in the preview panel.
  useEffect(() => {
    const container = previewContainer.current;
    const documentBlob = docxPreview;
    if (!container || !documentBlob) {
      container?.replaceChildren();
      return;
    }

    const renderContainer: HTMLDivElement = container;
    renderContainer.replaceChildren();
    let isActive = true;
    let resizeObserver: ResizeObserver | undefined;

    async function renderPreview() {
      try {
        const { renderAsync } = await import("docx-preview");
        if (!isActive) {
          return;
        }

        await renderAsync(documentBlob, renderContainer, renderContainer, {
          breakPages: true,
          inWrapper: true,
        });

        if (isActive) {
          applyPreviewTableOffsets(renderContainer, previewTableOffsets);
          resizeObserver = new ResizeObserver(() =>
            fitDocxPages(renderContainer),
          );
          resizeObserver.observe(renderContainer);
          fitDocxPages(renderContainer);
          setIsPreviewing(false);
        }
      } catch (caughtError) {
        console.error("DOCX preview failed:", caughtError);
        if (isActive) {
          renderContainer.replaceChildren();
          setPreviewError(
            "The document was converted, but its preview could not be displayed. You can still download it.",
          );
          setIsPreviewing(false);
        }
      }
    }

    void renderPreview();

    return () => {
      isActive = false;
      resizeObserver?.disconnect();
      renderContainer.replaceChildren();
    };
  }, [docxPreview, previewTableOffsets]);

  // Updates the selected PDF and clears the previous document preview.
  function handleFileChange(event: ChangeEvent<HTMLInputElement>) {
    const selectedFile = event.currentTarget.files?.[0] ?? null;
    setFile(selectedFile);
    setDocxPreview(null);
    setDownloadFileName(null);
    setPreviewTableOffsets([]);
    setIsPreviewing(false);
    setPreviewError("");
    setError("");
  }

  // Sends the selected PDF to the converter and prepares its Word preview.
  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!file) {
      setError("Choose a PDF file first.");
      return;
    }

    setIsConverting(true);
    setIsPreviewing(true);
    setDocxPreview(null);
    setDownloadFileName(null);
    setPreviewError("");
    setError("");

    try {
      const formData = new FormData();
      formData.append("file", file);

      const response = await fetch("/api/convert", {
        method: "POST",
        body: formData,
      });

      if (!response.ok) {
        const result = (await response.json()) as { error?: string };
        throw new Error(result.error ?? "The PDF could not be converted.");
      }

      const docxBlob = await response.blob();
      const tableOffsets = readPreviewTableOffsets(
        response.headers.get("x-preview-table-offsets"),
      );
      const contentDisposition = response.headers.get("content-disposition");
      const responseFileName = contentDisposition?.match(
        /filename="([^"]+)"/i,
      )?.[1];
      setPreviewTableOffsets(tableOffsets);
      setDocxPreview(docxBlob);
      setDownloadFileName(
        responseFileName ?? file.name.replace(/\.pdf$/i, "") + ".docx",
      );
    } catch (caughtError) {
      setIsPreviewing(false);
      setError(
        caughtError instanceof Error
          ? caughtError.message
          : "The PDF could not be converted. Please try again.",
      );
    } finally {
      setIsConverting(false);
    }
  }

  // Downloads the converted Word document when the user requests it.
  function handleDownload() {
    if (!docxPreview || !downloadFileName) {
      return;
    }

    const downloadUrl = URL.createObjectURL(docxPreview);
    const downloadLink = document.createElement("a");
    downloadLink.href = downloadUrl;
    downloadLink.download = downloadFileName;
    document.body.appendChild(downloadLink);
    downloadLink.click();
    downloadLink.remove();
    window.setTimeout(() => URL.revokeObjectURL(downloadUrl), 1000);
  }

  return (
    <main className="min-h-screen bg-neutral-950 px-5 py-8 text-neutral-100 sm:px-8 sm:py-12">
      <div className="mx-auto grid w-full max-w-7xl gap-6 lg:grid-cols-[minmax(340px,0.82fr)_minmax(0,1.18fr)] lg:gap-8">
        <section className="self-center rounded-2xl border border-neutral-800 bg-neutral-900 p-8 shadow-xl shadow-black/20 sm:p-10">
          <p className="mb-3 text-sm font-semibold uppercase tracking-[0.18em] text-neutral-400">
            PDF to Word
          </p>
          <h1 className="text-3xl font-semibold tracking-tight">
            Keep your PDF layout
          </h1>
          <p className="mt-3 leading-7 text-neutral-400">
            Convert a digital PDF into a Word document with text and images
            positioned on the page.
          </p>

          <form className="mt-8 space-y-5" onSubmit={handleSubmit}>
            <label
              className="block rounded-xl border-2 border-dashed border-neutral-700 p-6 transition-colors hover:border-neutral-500"
              htmlFor="pdf-file"
            >
              <span className="mb-2 block font-medium">Choose a PDF file</span>
              <input
                accept="application/pdf,.pdf"
                className="block w-full text-sm text-neutral-300 file:mr-4 file:rounded-lg file:border-0 file:bg-neutral-800 file:px-4 file:py-2 file:font-semibold file:text-neutral-100 hover:file:bg-neutral-700"
                disabled={isConverting}
                id="pdf-file"
                name="file"
                onChange={handleFileChange}
                type="file"
              />
              <span className="mt-3 block break-all text-sm text-neutral-500">
                {file
                  ? file.name
                  : "Only PDFs with selectable text are supported."}
              </span>
            </label>

            {error && (
              <p className="text-sm text-neutral-200" role="alert">
                {error}
              </p>
            )}

            <button
              className="w-full rounded-lg bg-neutral-100 px-5 py-3 font-semibold text-neutral-950 transition-colors hover:bg-white disabled:cursor-not-allowed disabled:bg-neutral-700 disabled:text-neutral-400"
              disabled={!file || isConverting}
              type="submit"
            >
              {isConverting ? "Converting..." : "Convert"}
            </button>
          </form>

          {docxPreview && downloadFileName && (
            <button
              className="mt-4 w-full rounded-lg border border-neutral-600 px-5 py-3 font-semibold text-neutral-100 transition-colors hover:bg-neutral-800"
              onClick={handleDownload}
              type="button"
            >
              Download Word document
            </button>
          )}
        </section>

        <section
          aria-label="Word document preview"
          className="flex min-h-[560px] flex-col overflow-hidden rounded-2xl border border-neutral-800 bg-neutral-900 shadow-xl shadow-black/20 lg:min-h-[680px]"
        >
          <div className="flex items-center justify-between gap-4 border-b border-neutral-800 px-5 py-4">
            <div className="min-w-0">
              <h2 className="font-semibold">Word preview</h2>
              <p className="mt-1 truncate text-sm text-neutral-500">
                {docxPreview
                  ? file?.name.replace(/\.pdf$/i, ".docx")
                  : "Convert a PDF to preview the Word document"}
              </p>
            </div>
            {docxPreview && (
              <span className="shrink-0 rounded-full bg-neutral-800 px-3 py-1 text-xs font-medium text-neutral-300">
                DOCX
              </span>
            )}
          </div>

          <div className="min-h-0 flex-1 overflow-auto bg-neutral-950 p-4">
            {docxPreview ? (
              <>
                {isPreviewing && (
                  <p className="mb-3 text-center text-sm text-neutral-400">
                    Preparing Word preview...
                  </p>
                )}
                {previewError && (
                  <p className="mb-3 text-center text-sm text-neutral-200" role="alert">
                    {previewError}
                  </p>
                )}
                <div
                  className="min-h-[500px]"
                  ref={previewContainer}
                  aria-label="Converted Word document"
                />
              </>
            ) : (
              <div className="flex min-h-[500px] flex-col items-center justify-center rounded-lg border-2 border-dashed border-neutral-700 bg-neutral-900 px-6 text-center">
                <svg
                  aria-hidden="true"
                  className="mb-4 h-12 w-12 text-neutral-600"
                  fill="none"
                  viewBox="0 0 48 48"
                >
                  <path
                    d="M14 5.5h13l9 9v27H14a4 4 0 0 1-4-4v-28a4 4 0 0 1 4-4Z"
                    stroke="currentColor"
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeWidth="2"
                  />
                  <path
                    d="M27 6v10h9M17 25h16M17 32h16"
                    stroke="currentColor"
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeWidth="2"
                  />
                </svg>
                <p className="font-medium text-neutral-200">
                  {isPreviewing ? "Converting your PDF" : "No Word preview yet"}
                </p>
                <p className="mt-1 text-sm text-neutral-500">
                  {isPreviewing
                    ? "The converted document will appear here."
                    : file
                      ? "Convert your PDF to see the Word document here."
                      : "Choose a PDF and convert it to preview the Word document here."}
                </p>
              </div>
            )}
          </div>
        </section>
      </div>
    </main>
  );
}
