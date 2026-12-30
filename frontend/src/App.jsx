import { useState } from "react";
import "./App.css";
import { Analytics } from '@vercel/analytics/react';

function App() {
  const [file, setFile] = useState(null);
  const [error, setError] = useState("");
  const [success, setSuccess] = useState("");
  const [loading, setLoading] = useState(false);

  function selectFile(selectedFile) {
    setError("");
    setSuccess("");

    if (!selectedFile) return;

    if (!selectedFile.name.toLowerCase().endsWith(".docx")) {
      setError("Please select a valid .docx file.");
      setFile(null);
      return;
    }

    setFile(selectedFile);
  }

  function handleDrop(event) {
    event.preventDefault();
    selectFile(event.dataTransfer.files[0]);
  }

  // Connect React to FastAPI
  async function uploadManuscript() {
  if (!file) {
    setError("Please select a manuscript.");
    return;
  }

  setLoading(true);
  setError("");
  setSuccess("");

  const formData = new FormData();
  formData.append("file", file);
  const API_URL = import.meta.env.VITE_API_URL;

  try {
    const response = await fetch(`${API_URL}/inp/upload`, {
    method: "POST",
    body: formData
});

    // Handle backend errors
    if (!response.ok) {
      const errorData = await response.json();

      throw new Error(
        errorData.detail || "Formatting failed."
      );
    }

    // Receive formatted Word file
    const blob = await response.blob();

    // Create download link
    const url = window.URL.createObjectURL(blob);

    const link = document.createElement("a");

    const originalName = file.name.replace(/\.docx$/i, "");

    link.href = url;
    link.download = `JSST_Formatted_${originalName}.docx`;

    document.body.appendChild(link);
    link.click();
    link.remove();

    setTimeout(() => {
      window.URL.revokeObjectURL(url);
    }, 1000);

    setSuccess(
      "Manuscript formatted successfully! Download started."
    );

  } catch (err) {
    console.error("Formatting error:", err);
    setError(err.message);
  } finally {
    setLoading(false);
  }
}

  return (
    <div className="app">

      <header className="header">
        <div className="header-content">

          <div className="logo">JSST</div>

          <div>
            <h1>
              Journal of Safe and Sustainable Transportation
            </h1>

            <p>Manuscript Formatting System</p>
          </div>

        </div>
      </header>

      <main className="container">

        <div className="intro">
          <h2>Manuscript Formatter</h2>

          <p>
            Upload your research manuscript to format it
            according to JSST journal guidelines.
          </p>
        </div>

        <section className="upload-card">

          <h3>Upload Manuscript</h3>

          <div
            className="drop-zone"
            onDragOver={(event) => event.preventDefault()}
            onDrop={handleDrop}
          >

            <div className="upload-icon">⇧</div>

            <h3>Drag and drop your manuscript here</h3>

            <p>or select a file from your computer</p>

            <label className="browse-button">
              Browse Files

              <input
                type="file"
                accept=".docx"
                hidden
                onChange={(event) => {
                  selectFile(event.target.files[0]);
                  event.target.value = "";
                }}
              />
            </label>

            <p className="file-type">
              Supported format: Microsoft Word (.docx)
            </p>

          </div>

          {file && (
            <div className="file-info">

              <span>
                Selected file: {file.name}
              </span>

              <button
                disabled={loading}
                onClick={() => {
                  setFile(null);
                  setSuccess("");
                  setError("");
                }}
              >
                Remove
              </button>

            </div>
          )}

          <div className="rules">

            <h3>JSST Formatting Guidelines</h3>

            <ul>
              <li>Paper size: A4</li>
              <li>Font: Times New Roman</li>
              <li>Body font size: 11 pt</li>
              <li>Line spacing: 1.5</li>
              <li>Margins: 1 inch</li>
              <li>Text alignment: Justified</li>
            </ul>

          </div>

          <button
            className="format-button"
            disabled={!file || loading}
            onClick={uploadManuscript}
          >
            {loading ? "Uploading..." : "Format Manuscript"}
          </button>

          {success && (
            <div className="success-message">
              {success}
            </div>
          )}

          {error && (
            <p className="error">{error}</p>
          )}

        </section>

      </main>

      <footer className="footer">
        © Journal of Safe and Sustainable Transportation
      </footer>
      <Analytics />
    </div>
  );
}

export default App;