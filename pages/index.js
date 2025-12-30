import React, { useEffect, useState, useCallback, useRef } from "react";
import dynamic from "next/dynamic";
import mammoth from "mammoth";
import ExcelJS from "exceljs";

// Dynamic import for PDF viewer only
const DocViewer = dynamic(() => import("@cyntler/react-doc-viewer"), {
  ssr: false,
  loading: () => (
    <div style={{ padding: '20px', textAlign: 'center' }}>Loading viewer...</div>
  )
});

import { DocViewerRenderers } from "@cyntler/react-doc-viewer";

// Document files configuration
const documents = [
  { uri: "/demo.pdf", fileName: "demo.pdf", fileType: "pdf" },
  { uri: "/demo.docx", fileName: "demo.docx", fileType: "docx" },
  { uri: "/demo.xlsx", fileName: "demo.xlsx", fileType: "xlsx" },
  { uri: "/demo.pptx", fileName: "demo.pptx", fileType: "pptx" },
];

function Home() {
  const [isClient, setIsClient] = useState(false);
  const [activeIndex, setActiveIndex] = useState(0);
  const [docxContent, setDocxContent] = useState("");
  const [xlsxContent, setXlsxContent] = useState("");
  const [pptxReady, setPptxReady] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  
  const pptxContainerRef = useRef(null);
  const pptxLibRef = useRef(null);
  const pptxPreviewerRef = useRef(null);

  const activeDoc = documents[activeIndex];

  // Initialize client-side and load pptx-preview library
  useEffect(() => {
    setIsClient(true);

    // Dynamic import of pptx-preview library (client-side only)
    import('pptx-preview').then((module) => {
      pptxLibRef.current = module;
    }).catch((err) => {
      console.error('Failed to load pptx-preview library:', err);
    });
  }, []);

  // Load DOCX content using mammoth.js
  const loadDocx = useCallback(async (uri) => {
    setLoading(true);
    setError("");
    try {
      const response = await fetch(uri);
      const arrayBuffer = await response.arrayBuffer();
      const result = await mammoth.convertToHtml({ arrayBuffer });
      setDocxContent(result.value);
    } catch (err) {
      setError(`Failed to load DOCX: ${err.message}`);
    }
    setLoading(false);
  }, []);

  // Load XLSX content using ExcelJS
  const loadXlsx = useCallback(async (uri) => {
    setLoading(true);
    setError("");
    try {
      const response = await fetch(uri);
      const arrayBuffer = await response.arrayBuffer();
      
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(arrayBuffer);
      
      const worksheet = workbook.worksheets[0];
      
      let html = '<table>';
      worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
        html += '<tr>';
        row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
          const tag = rowNumber === 1 ? 'th' : 'td';
          const value = cell.value !== null && cell.value !== undefined ? cell.value : '';
          let displayValue = value;
          if (typeof value === 'object' && value !== null) {
            if (value.text) displayValue = value.text;
            else if (value.result) displayValue = value.result;
            else displayValue = JSON.stringify(value);
          }
          html += `<${tag}>${displayValue}</${tag}>`;
        });
        html += '</tr>';
      });
      html += '</table>';
      
      setXlsxContent(html);
    } catch (err) {
      setError(`Failed to load XLSX: ${err.message}`);
    }
    setLoading(false);
  }, []);

  // Load PPTX content using pptx-preview
  const loadPptx = useCallback(async (uri) => {
    setLoading(true);
    setError("");
    setPptxReady(false);
    
    try {
      // Wait for container to be available
      if (!pptxContainerRef.current) {
        throw new Error('PPTX container not mounted');
      }

      // Wait for library to be available
      if (!pptxLibRef.current) {
        // Try to load it again
        const module = await import('pptx-preview');
        pptxLibRef.current = module;
      }

      // Clear previous content
      pptxContainerRef.current.innerHTML = '';
      
      // Destroy previous previewer
      if (pptxPreviewerRef.current) {
        try {
          pptxPreviewerRef.current.destroy();
        } catch (e) {}
        pptxPreviewerRef.current = null;
      }

      // Initialize previewer with 'list' mode to show all slides
      const previewer = pptxLibRef.current.init(pptxContainerRef.current, {
        width: 900,
        height: 506, // 16:9 aspect ratio
        mode: 'list' // Show all slides vertically
      });
      pptxPreviewerRef.current = previewer;

      // Fetch PPTX file
      const response = await fetch(uri);
      const arrayBuffer = await response.arrayBuffer();

      // Preview the PPTX file
      await previewer.preview(arrayBuffer);
      
      setPptxReady(true);
    } catch (err) {
      console.error('PPTX load error:', err);
      setError(`Failed to load PPTX: ${err.message}`);
    }
    setLoading(false);
  }, []);

  // Load content when active document changes
  useEffect(() => {
    if (!isClient) return;

    setError("");
    
    if (activeDoc.fileType === "docx") {
      loadDocx(activeDoc.uri);
    } else if (activeDoc.fileType === "xlsx") {
      loadXlsx(activeDoc.uri);
    } else if (activeDoc.fileType === "pptx") {
      // Small delay to ensure container is mounted
      setTimeout(() => {
        loadPptx(activeDoc.uri);
      }, 100);
    }
  }, [activeIndex, isClient, activeDoc, loadDocx, loadXlsx, loadPptx]);

  if (!isClient) {
    return <div style={{ padding: '20px', textAlign: 'center' }}>Loading...</div>;
  }

  const goToPrev = () => setActiveIndex((i) => Math.max(0, i - 1));
  const goToNext = () => setActiveIndex((i) => Math.min(documents.length - 1, i + 1));

  // Render content based on file type
  const renderContent = () => {
    if (loading) {
      return (
        <div style={styles.centerMessage}>
          <div style={styles.spinner}></div>
          <p>Loading {activeDoc.fileName}...</p>
        </div>
      );
    }

    if (error) {
      return (
        <div style={styles.errorMessage}>
          <p>⚠️ {error}</p>
        </div>
      );
    }

    switch (activeDoc.fileType) {
      case "pdf":
  return (
      <DocViewer
            documents={[{ uri: activeDoc.uri, fileName: activeDoc.fileName }]}
        pluginRenderers={DocViewerRenderers}
            style={{ height: "calc(100vh - 60px)" }}
            config={{ header: { disableHeader: true } }}
          />
        );

      case "docx":
        return (
          <div style={styles.documentContainer}>
            <div
              style={styles.docxContent}
              dangerouslySetInnerHTML={{ __html: docxContent || "<p>Loading DOCX...</p>" }}
            />
          </div>
        );

      case "xlsx":
        return (
          <div style={styles.documentContainer}>
            <div
              style={styles.xlsxContent}
              dangerouslySetInnerHTML={{ __html: xlsxContent || "<p>Loading XLSX...</p>" }}
            />
          </div>
        );

      case "pptx":
        // PPTX content is rendered in a persistent container outside renderContent()
        // This just returns null - the actual container is always mounted
        return null;

      default:
        return <div style={styles.centerMessage}>Unsupported file type</div>;
    }
  };

  return (
    <div style={styles.container}>
      {/* Header Navigation */}
      <div style={styles.header}>
        <span style={styles.fileName}>{activeDoc.fileName}</span>
        <div style={styles.navigation}>
          <button
            onClick={goToPrev}
            disabled={activeIndex === 0}
            style={{
              ...styles.navButton,
              opacity: activeIndex === 0 ? 0.5 : 1,
            }}
          >
            ←
          </button>
          <span style={styles.docCount}>
            Document {activeIndex + 1} of {documents.length}
          </span>
          <button
            onClick={goToNext}
            disabled={activeIndex === documents.length - 1}
            style={{
              ...styles.navButton,
              opacity: activeIndex === documents.length - 1 ? 0.5 : 1,
            }}
          >
            →
          </button>
        </div>
      </div>

      {/* Document Content */}
      <div style={styles.content}>{renderContent()}</div>

      {/* PPTX Container - Always mounted but hidden when not active */}
      <div style={{ 
        display: activeDoc.fileType === 'pptx' ? 'block' : 'none',
        position: activeDoc.fileType === 'pptx' ? 'absolute' : 'fixed',
        top: activeDoc.fileType === 'pptx' ? '60px' : '-9999px',
        left: 0,
        right: 0,
        bottom: 0,
        overflow: 'auto',
        backgroundColor: '#f0f0f0',
        zIndex: activeDoc.fileType === 'pptx' ? 10 : -1,
      }}>
        {/* Info banner */}
        <div style={{
          backgroundColor: "#3d3d3d",
          color: "#fff",
          padding: "12px 20px",
          display: "flex",
          justifyContent: "space-between",
          alignItems: "center",
          fontSize: "14px",
          gap: "20px",
          position: "sticky",
          top: 0,
          zIndex: 100,
        }}>
          <span>📊 PPTX Preview - {pptxReady ? `Loaded (34 slides)` : 'Loading...'}</span>
          <a 
            href={activeDoc.uri} 
            download={activeDoc.fileName}
            style={{
              backgroundColor: "#0066cc",
              color: "#fff",
              padding: "8px 16px",
              borderRadius: "4px",
              textDecoration: "none",
              fontWeight: "bold",
              fontSize: "13px",
              whiteSpace: "nowrap",
            }}
          >
            ⬇️ Download Full File
          </a>
        </div>
        {/* PPTX slides container - always in DOM */}
        <div style={{ padding: "20px" }}>
          <div
            ref={pptxContainerRef}
            id="pptx-container"
            style={{
              maxWidth: "1200px",
              margin: "0 auto",
              backgroundColor: "#fff",
              borderRadius: "8px",
              padding: "20px",
              minHeight: "500px",
            }}
          />
        </div>
      </div>
    </div>
  );
}

// Styles
const styles = {
  container: {
    display: "flex",
    flexDirection: "column",
    height: "100vh",
    backgroundColor: "#1a1a1a",
    color: "#fff",
  },
  header: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "center",
    padding: "10px 20px",
    backgroundColor: "#2d2d2d",
    borderBottom: "1px solid #444",
  },
  fileName: {
    fontWeight: "bold",
    fontSize: "14px",
  },
  navigation: {
    display: "flex",
    alignItems: "center",
    gap: "10px",
  },
  navButton: {
    background: "#444",
    border: "none",
    color: "#fff",
    padding: "8px 16px",
    borderRadius: "4px",
    cursor: "pointer",
    fontSize: "16px",
  },
  docCount: {
    fontSize: "14px",
    color: "#aaa",
  },
  content: {
    flex: 1,
    overflow: "auto",
  },
  documentContainer: {
    padding: "20px",
    backgroundColor: "#fff",
    minHeight: "100%",
  },
  docxContent: {
    maxWidth: "800px",
    margin: "0 auto",
    padding: "40px",
    backgroundColor: "#fff",
    color: "#333",
    fontFamily: "Georgia, serif",
    lineHeight: "1.6",
    boxShadow: "0 0 20px rgba(0,0,0,0.1)",
  },
  xlsxContent: {
    overflow: "auto",
    backgroundColor: "#fff",
    color: "#333",
  },
  pptxContainer: {
    backgroundColor: "#2b2b2b",
    minHeight: "100%",
    padding: "20px",
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
  },
  pptxInfoBanner: {
    backgroundColor: "#3d3d3d",
    color: "#fff",
    padding: "12px 20px",
    borderRadius: "8px",
    marginBottom: "20px",
    display: "flex",
    justifyContent: "space-between",
    alignItems: "center",
    width: "100%",
    maxWidth: "1200px",
    fontSize: "14px",
    gap: "20px",
  },
  downloadLink: {
    backgroundColor: "#0066cc",
    color: "#fff",
    padding: "8px 16px",
    borderRadius: "4px",
    textDecoration: "none",
    fontWeight: "bold",
    fontSize: "13px",
    whiteSpace: "nowrap",
  },
  pptxContent: {
    width: "100%",
    maxWidth: "1200px",
    backgroundColor: "#fff",
    borderRadius: "8px",
    overflow: "auto",
    padding: "20px",
  },
  centerMessage: {
    display: "flex",
    flexDirection: "column",
    justifyContent: "center",
    alignItems: "center",
    height: "100%",
    padding: "40px",
    textAlign: "center",
    backgroundColor: "#f5f5f5",
    color: "#333",
  },
  errorMessage: {
    display: "flex",
    justifyContent: "center",
    alignItems: "center",
    height: "100%",
    padding: "40px",
    backgroundColor: "#fff5f5",
    color: "#c00",
  },
  spinner: {
    width: "50px",
    height: "50px",
    border: "5px solid rgba(255, 255, 255, 0.1)",
    borderTop: "5px solid #0066cc",
    borderRadius: "50%",
    animation: "spin 0.8s linear infinite",
  },
};

export default Home;
