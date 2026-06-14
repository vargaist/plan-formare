import React from "react";
import { AbsoluteFill, useCurrentFrame } from "remotion";

/**
 * Animated film grain using an SVG turbulence filter whose seed changes
 * every frame, so the grain "boils" the way real film stock does.
 */
export const FilmGrain: React.FC<{ opacity?: number }> = ({
  opacity = 0.16,
}) => {
  const frame = useCurrentFrame();
  const seed = frame % 50;

  return (
    <AbsoluteFill
      style={{
        opacity,
        mixBlendMode: "overlay",
        pointerEvents: "none",
      }}
    >
      <svg width="100%" height="100%">
        <filter id={`grain-${seed}`}>
          <feTurbulence
            type="fractalNoise"
            baseFrequency="0.9"
            numOctaves={2}
            seed={seed}
            stitchTiles="stitch"
          />
          <feColorMatrix type="saturate" values="0" />
        </filter>
        <rect
          width="100%"
          height="100%"
          filter={`url(#grain-${seed})`}
        />
      </svg>
    </AbsoluteFill>
  );
};
