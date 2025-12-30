'use client';

import React, { useState, useEffect, useRef } from 'react';

// Types
interface FileValidationResult {
  valid: boolean;
  error?: string;
}

// Helper: Format bytes to human-readable size
const formatBytes = (bytes: number): string => {
  if (bytes === 0) return '0 Bytes';
  const k = 1024;
  const sizes = ['Bytes', 'KB', 'MB', 'GB'];
  const i = Math.floor(Math.log(bytes) / Math.log(k));
  return Math.round((bytes / Math.pow(k, i)) * 100) / 100 + ' ' + sizes[i];
};

// Helper: Validate PPTX file
const validatePptxFile = (file: File): FileValidationResult => {
  const maxSize = 25 * 1024 * 1024; // 25MB in bytes

  // Check file extension
  if (!file.name.toLowerCase().endsWith('.pptx')) {
    return { valid: false, error: 'Invalid file type. Please select a .pptx file.' };
  }

  // Check file size
  if (file.size > maxSize) {
    return { valid: false, error: `File size exceeds 25MB limit. Current size: ${formatBytes(file.size)}` };
  }

  return { valid: true };
};

const PptxPreviewPage: React.FC = () => {
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState<string>('');
  const [isClient, setIsClient] = useState(false);
  const [renderId, setRenderId] = useState(0);
  const containerRef = useRef<HTMLDivElement>(null);

  // pptx-preview library must be imported only on client-side
  const pptxPreviewRef = useRef<any>(null);
  const pptxInitRef = useRef<any>(null);

  useEffect(() => {
    setIsClient(true);

    // Dynamic import of pptx-preview library (client-side only)
    // This ensures the library doesn't cause SSR issues in Next.js
    import('pptx-preview').then((module) => {
      // Store the init function from the library
      pptxInitRef.current = module.init || module.default?.init;
    }).catch((err) => {
      console.error('Failed to load pptx-preview library:', err);
      setError('Failed to load PPTX viewer library');
    });
  }, []);

  const handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setError('');
    const validation = validatePptxFile(file);

    if (!validation.valid) {
      setError(validation.error || 'Invalid file');
      setSelectedFile(null);
      return;
    }

    setSelectedFile(file);
  };

  const handlePreview = async () => {
    if (!selectedFile || !containerRef.current || !pptxInitRef.current) {
      setError('No file selected or viewer not ready');
      return;
    }

    setIsLoading(true);
    setError('');
    const currentRenderId = renderId + 1;
    setRenderId(currentRenderId);

    try {
      // Clear previous content before rendering
      containerRef.current.innerHTML = '';

      // Initialize pptx-preview with container and dimensions
      // According to library docs: init(container, { width, height })
      const pptxViewer = pptxInitRef.current(containerRef.current, {
        width: 960,
        height: 540
      });

      // Store the viewer instance
      pptxPreviewRef.current = pptxViewer;

      // Read file as ArrayBuffer
      const arrayBuffer = await selectedFile.arrayBuffer();

      // Check if this render was cancelled (user clicked Clear while loading)
      if (currentRenderId !== renderId + 1) {
        return; // Ignore stale render
      }

      // Render PPTX using the viewer's preview method
      // According to library docs: viewer.preview(arrayBuffer)
      await pptxViewer.preview(arrayBuffer);

    } catch (err) {
      if (currentRenderId === renderId + 1) {
        setError(`Failed to render PPTX: ${err instanceof Error ? err.message : 'Unknown error'}`);
      }
    } finally {
      if (currentRenderId === renderId + 1) {
        setIsLoading(false);
      }
    }
  };

  const handleClear = () => {
    setSelectedFile(null);
    setError('');
    setIsLoading(false);
    setRenderId(prev => prev + 1); // Increment to cancel any ongoing render

    if (containerRef.current) {
      containerRef.current.innerHTML = '';
    }
  };

  // Auto-preview on file select (optional - can be disabled)
  useEffect(() => {
    if (selectedFile && isClient && pptxInitRef.current) {
      handlePreview();
    }
  }, [selectedFile, isClient]);

  if (!isClient) {
    return (
      <div style={styles.container}>
        <div style={styles.centerMessage}>Loading...</div>
      </div>
    );
  }

  return (
    <div style={styles.container}>
      <div style={styles.header}>
        <h1 style={styles.title}>PPTX Preview</h1>
        <p style={styles.subtitle}>Upload a PowerPoint file (.pptx) to preview it in the browser</p>
      </div>

      <div style={styles.controls}>
        <div style={styles.uploadSection}>
          <input
            type="file"
            accept=".pptx"
            onChange={handleFileChange}
            style={styles.fileInput}
            id="pptx-file-input"
          />
          <label htmlFor="pptx-file-input" style={styles.fileLabel}>
            Choose PPTX File
          </label>

          {selectedFile && (
            <div style={styles.fileInfo}>
              <p style={styles.fileName}>
                <strong>File:</strong> {selectedFile.name}
              </p>
              <p style={styles.fileSize}>
                <strong>Size:</strong> {formatBytes(selectedFile.size)}
              </p>
            </div>
          )}
        </div>

        <div style={styles.buttonGroup}>
          <button
            onClick={handlePreview}
            disabled={!selectedFile || isLoading}
            style={{
              ...styles.button,
              ...styles.previewButton,
              opacity: !selectedFile || isLoading ? 0.5 : 1,
            }}
          >
            {isLoading ? 'Loading...' : 'Preview'}
          </button>

          <button
            onClick={handleClear}
            disabled={!selectedFile && !error}
            style={{
              ...styles.button,
              ...styles.clearButton,
              opacity: !selectedFile && !error ? 0.5 : 1,
            }}
          >
            Clear
          </button>
        </div>
      </div>

      {error && (
        <div style={styles.errorMessage}>
          <p>⚠️ {error}</p>
        </div>
      )}

      {isLoading && (
        <div style={styles.loadingMessage}>
          <div style={styles.spinner}></div>
          <p>Rendering presentation...</p>
        </div>
      )}

      {/* PPTX Render Container */}
      <div
        ref={containerRef}
        id="pptx-container"
        style={styles.previewContainer}
      />
    </div>
  );
};

// Styles
const styles: { [key: string]: React.CSSProperties } = {
  container: {
    minHeight: '100vh',
    backgroundColor: '#f5f5f5',
    padding: '20px',
  },
  header: {
    textAlign: 'center',
    marginBottom: '30px',
  },
  title: {
    fontSize: '32px',
    fontWeight: 'bold',
    color: '#333',
    marginBottom: '10px',
  },
  subtitle: {
    fontSize: '16px',
    color: '#666',
  },
  controls: {
    maxWidth: '800px',
    margin: '0 auto 30px',
    backgroundColor: '#fff',
    padding: '30px',
    borderRadius: '8px',
    boxShadow: '0 2px 10px rgba(0,0,0,0.1)',
  },
  uploadSection: {
    marginBottom: '20px',
  },
  fileInput: {
    display: 'none',
  },
  fileLabel: {
    display: 'inline-block',
    padding: '12px 24px',
    backgroundColor: '#0066cc',
    color: '#fff',
    borderRadius: '6px',
    cursor: 'pointer',
    fontWeight: 'bold',
    fontSize: '14px',
  },
  fileInfo: {
    marginTop: '15px',
    padding: '15px',
    backgroundColor: '#f9f9f9',
    borderRadius: '6px',
    borderLeft: '4px solid #0066cc',
  },
  fileName: {
    margin: '0 0 8px 0',
    color: '#333',
    fontSize: '14px',
  },
  fileSize: {
    margin: '0',
    color: '#666',
    fontSize: '14px',
  },
  buttonGroup: {
    display: 'flex',
    gap: '15px',
    flexWrap: 'wrap',
  },
  button: {
    padding: '12px 30px',
    fontSize: '14px',
    fontWeight: 'bold',
    borderRadius: '6px',
    border: 'none',
    cursor: 'pointer',
    transition: 'opacity 0.2s',
  },
  previewButton: {
    backgroundColor: '#28a745',
    color: '#fff',
  },
  clearButton: {
    backgroundColor: '#dc3545',
    color: '#fff',
  },
  errorMessage: {
    maxWidth: '800px',
    margin: '0 auto 20px',
    padding: '15px 20px',
    backgroundColor: '#fff5f5',
    color: '#c00',
    borderRadius: '6px',
    border: '1px solid #ffcccc',
    textAlign: 'center',
  },
  loadingMessage: {
    maxWidth: '800px',
    margin: '0 auto 20px',
    padding: '20px',
    textAlign: 'center',
    backgroundColor: '#fff',
    borderRadius: '6px',
    boxShadow: '0 2px 10px rgba(0,0,0,0.1)',
  },
  spinner: {
    width: '40px',
    height: '40px',
    border: '4px solid #ddd',
    borderTop: '4px solid #0066cc',
    borderRadius: '50%',
    animation: 'spin 1s linear infinite',
    margin: '0 auto 15px',
  },
  previewContainer: {
    maxWidth: '100%',
    margin: '0 auto',
    backgroundColor: '#f0f0f0',
    borderRadius: '8px',
    padding: '20px',
    boxShadow: '0 2px 10px rgba(0,0,0,0.1)',
    minHeight: '400px',
  },
  centerMessage: {
    display: 'flex',
    justifyContent: 'center',
    alignItems: 'center',
    height: '100vh',
    fontSize: '18px',
    color: '#666',
  },
};

export default PptxPreviewPage;
