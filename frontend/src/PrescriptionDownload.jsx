
import React, { useState } from "react";
import { useParams } from "react-router-dom";
import Header from "./components/Header/Header";
import Sidebar from "./components/Sidebar/Sidebar";
import toast, { Toaster } from "react-hot-toast";
import {
  FaDownload,
  FaFileArchive,
  FaCheckCircle,
  FaTimesCircle,
} from "react-icons/fa";
import "./PrescriptionDownload.css";

const API_BASE_URL = "https://rxpllnx.digilateral.com";

const formatBytes = (bytes) => {
  if (!Number.isFinite(bytes) || bytes <= 0) return "0 MB";

  const units = ["Bytes", "KB", "MB", "GB", "TB"];
  const index = Math.min(
    Math.floor(Math.log(bytes) / Math.log(1024)),
    units.length - 1
  );

  return `${(bytes / Math.pow(1024, index)).toFixed(2)} ${units[index]}`;
};

const PrescriptionDownload = () => {
  const { id } = useParams();

  const [downloading, setDownloading] = useState(false);
  const [progress, setProgress] = useState(0);
  const [downloadedBytes, setDownloadedBytes] = useState(0);
  const [totalBytes, setTotalBytes] = useState(null);
  const [speed, setSpeed] = useState(0);
  const [status, setStatus] = useState("idle");

  const handleDownload = async () => {
    const authToken = sessionStorage.getItem("AuthToken");
    const userId = sessionStorage.getItem("UserId") || id;

    if (!authToken || !userId) {
      toast.error("Your login session is missing. Please log in again.");
      return;
    }

    if (!window.showSaveFilePicker) {
      toast.error(
        "Please use the latest Google Chrome or Microsoft Edge to download large files."
      );
      return;
    }

    let fileHandle;
    let writable;

    try {
      setDownloading(true);
      setStatus("downloading");
      setProgress(0);
      setDownloadedBytes(0);
      setTotalBytes(null);
      setSpeed(0);

      // Ask the user where to save the ZIP.
      fileHandle = await window.showSaveFilePicker({
        suggestedName: "RXPL_Prescription_Export.zip",
        types: [
          {
            description: "ZIP Archive",
            accept: {
              "application/zip": [".zip"],
            },
          },
        ],
      });

      const token = authToken.startsWith("Bearer ")
        ? authToken
        : `Bearer ${authToken}`;

      const response = await fetch(
        `${API_BASE_URL}/api/export-prescriptions/${encodeURIComponent(userId)}`,
        {
          method: "GET",
          headers: {
            token,
            Accept: "application/zip",
          },
        }
      );

      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(
          `Export failed (${response.status}): ${errorText.slice(0, 300)}`
        );
      }

      if (!response.body) {
        throw new Error("Your browser does not support response streaming.");
      }

      // Content-Length must be exposed by the API's CORS response
      // for an accurate percentage to be available here.
      const contentLength = response.headers.get("Content-Length");
      const parsedTotal = contentLength ? Number(contentLength) : 0;

      const total =
        Number.isFinite(parsedTotal) && parsedTotal > 0
          ? parsedTotal
          : null;

      setTotalBytes(total);

      writable = await fileHandle.createWritable();

      const reader = response.body.getReader();
      const startTime = Date.now();
      let received = 0;
      let lastSpeedUpdate = startTime;
      let lastSpeedBytes = 0;

      while (true) {
        const { done, value } = await reader.read();

        if (done) break;

        await writable.write(value);

        received += value.byteLength;
        setDownloadedBytes(received);

        if (total) {
          setProgress(Math.min(100, (received / total) * 100));
        }

        const now = Date.now();

        if (now - lastSpeedUpdate >= 1000) {
          const elapsedSeconds = (now - lastSpeedUpdate) / 1000;
          const currentSpeed =
            (received - lastSpeedBytes) / elapsedSeconds;

          setSpeed(currentSpeed);
          lastSpeedBytes = received;
          lastSpeedUpdate = now;
        }
      }

      await writable.close();
      writable = null;

      setProgress(100);
      setStatus("completed");
      setDownloading(false);

      toast.success("Prescription export downloaded successfully!");
    } catch (error) {
      console.error("Prescription download error:", error);

      if (writable) {
        try {
          await writable.abort();
        } catch (abortError) {
          console.error("Could not abort incomplete file:", abortError);
        }
      }

      if (error.name === "AbortError") {
        setStatus("idle");
        toast("Download cancelled.");
      } else {
        setStatus("error");
        toast.error(error.message || "Prescription download failed.");
      }

      setDownloading(false);
    }
  };

  const percentage = totalBytes
    ? Math.min(100, progress).toFixed(1)
    : null;

  return (
    <div className="prescription-download-page">
      <Toaster position="top-right" />

      <Sidebar isSidebarOpen={false} toggleSidebar={() => {}} />

      <main className="prescription-download-main">
        <Header pageName="Prescription Download" />

        <section className="prescription-download-content">
          <div className="prescription-download-card">
            <div className="prescription-download-icon">
              <FaFileArchive />
            </div>

            <h2>Prescription Export</h2>

            <p className="prescription-download-description">
              Download the complete prescription export, including
              Excel records, summary information and all associated
              prescription images.
            </p>

            <div className="prescription-download-info">
              <div>
                <span>Export package</span>
                <strong>Complete prescription data</strong>
              </div>

              <div>
                <span>File format</span>
                <strong>ZIP Archive</strong>
              </div>
            </div>

            {status === "completed" ? (
              <div className="prescription-success">
                <FaCheckCircle />
                <span>Download completed successfully!</span>
              </div>
            ) : status === "error" ? (
              <div className="prescription-error">
                <FaTimesCircle />
                <span>Download failed. Please try again.</span>
              </div>
            ) : null}

            <button
              className="prescription-download-button"
              onClick={handleDownload}
              disabled={downloading}
            >
              <FaDownload />
              {downloading ? "Downloading..." : "Download Prescriptions"}
            </button>

            {(downloading || status === "completed") && (
              <div className="prescription-progress-section">
                <div className="prescription-progress-heading">
                  <strong>Download progress</strong>

                  <strong>
                    {percentage !== null
                      ? `${percentage}%`
                      : "Calculating..."}
                  </strong>
                </div>

                <div className="prescription-progress-track">
                  <div
                    className={`prescription-progress-fill ${
                      totalBytes ? "" : "prescription-progress-indeterminate"
                    }`}
                    style={
                      totalBytes
                        ? { width: `${percentage}%` }
                        : undefined
                    }
                  />
                </div>

                <div className="prescription-progress-details">
                  <span>
                    {formatBytes(downloadedBytes)} downloaded
                  </span>

                  <span>
                    {totalBytes
                      ? `Total: ${formatBytes(totalBytes)}`
                      : "Total size unavailable"}
                  </span>
                </div>

                {downloading && (
                  <p className="prescription-speed">
                    Download speed: {formatBytes(speed)}/s
                  </p>
                )}
              </div>
            )}

            <p className="prescription-download-note">
              Keep this page open until the download finishes.
              Large exports may take several minutes.
            </p>
          </div>
        </section>
      </main>
    </div>
  );
};

export default PrescriptionDownload;
