import { ImageResponse } from "next/og";

export const alt = "omni-forge — Local-first document tools";
export const size = { width: 1200, height: 630 };
export const contentType = "image/png";

export default function OpenGraphImage() {
  return new ImageResponse(
    (
      <div
        style={{
          display: "flex",
          flexDirection: "column",
          justifyContent: "center",
          width: "100%",
          height: "100%",
          backgroundColor: "#0a0a0a",
          color: "#fafafa",
          padding: "64px",
          fontFamily: "sans-serif",
        }}
      >
        <div style={{ fontSize: 56, fontWeight: 700 }}>omni-forge</div>
        <div style={{ fontSize: 28, color: "#a3a3a3", marginTop: 16 }}>
          Private, browser-side file tools for DOCX, PDF, and PPTX.
        </div>
      </div>
    ),
    size
  );
}
