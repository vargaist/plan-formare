import React from "react";
import { AbsoluteFill, random, useCurrentFrame } from "remotion";

/**
 * Vertical film scratches and a few floating dust specks. Both flicker in
 * and out so they never sit in the same place for more than a moment, the
 * way damage drifts on a running print.
 */
export const Scratches: React.FC = () => {
  const frame = useCurrentFrame();
  const group = Math.floor(frame / 4);

  const scratches = new Array(4).fill(0).map((_, i) => {
    const key = `scratch-${group}-${i}`;
    const x = random(key + "x") * 100;
    const width = 0.5 + random(key + "w") * 1.5;
    const on = random(key + "on") > 0.45;
    const opacity = on ? 0.08 + random(key + "o") * 0.22 : 0;
    return { x, width, opacity, key };
  });

  const specks = new Array(7).fill(0).map((_, i) => {
    const key = `speck-${group}-${i}`;
    const x = random(key + "x") * 100;
    const y = random(key + "y") * 100;
    const size = 1 + random(key + "s") * 3;
    const on = random(key + "on") > 0.6;
    const dark = random(key + "d") > 0.5;
    return { x, y, size, on, dark, key };
  });

  return (
    <AbsoluteFill style={{ pointerEvents: "none" }}>
      {scratches.map((s) => (
        <div
          key={s.key}
          style={{
            position: "absolute",
            top: 0,
            bottom: 0,
            left: `${s.x}%`,
            width: `${s.width}px`,
            background: "rgba(255,255,255,0.9)",
            opacity: s.opacity,
          }}
        />
      ))}
      {specks.map((s) =>
        s.on ? (
          <div
            key={s.key}
            style={{
              position: "absolute",
              left: `${s.x}%`,
              top: `${s.y}%`,
              width: `${s.size}px`,
              height: `${s.size}px`,
              borderRadius: "50%",
              background: s.dark
                ? "rgba(0,0,0,0.55)"
                : "rgba(255,255,255,0.5)",
            }}
          />
        ) : null
      )}
    </AbsoluteFill>
  );
};
