import React from "react";
import { AbsoluteFill } from "remotion";

/** Soft darkened edges, like light falling off at the corners of the gate. */
export const Vignette: React.FC = () => (
  <AbsoluteFill
    style={{
      pointerEvents: "none",
      background:
        "radial-gradient(ellipse at center, rgba(0,0,0,0) 45%, rgba(0,0,0,0.55) 100%)",
    }}
  />
);
