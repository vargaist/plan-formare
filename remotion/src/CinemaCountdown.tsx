import React from "react";
import {
  AbsoluteFill,
  interpolate,
  random,
  useCurrentFrame,
  useVideoConfig,
} from "remotion";
import { FilmGrain } from "./components/FilmGrain";
import { Scratches } from "./components/Scratches";
import { Vignette } from "./components/Vignette";

export type CinemaCountdownProps = {
  startNumber: number;
  /** ink / line colour */
  inkColor: string;
  /** aged paper / film base tone */
  baseColor: string;
};

export const cinemaCountdownSchema = {
  startNumber: 10,
  inkColor: "#f4ead3",
  baseColor: "#1c150d",
} satisfies CinemaCountdownProps;

export const CinemaCountdown: React.FC<CinemaCountdownProps> = ({
  startNumber,
  inkColor,
  baseColor,
}) => {
  const frame = useCurrentFrame();
  const { fps, width, height } = useVideoConfig();

  const countFrames = startNumber * fps;
  const cx = width / 2;
  const cy = height / 2;
  const radius = Math.min(width, height) * 0.46;

  // Which number we are on and how far through its one-second beat.
  const secondIndex = Math.min(Math.floor(frame / fps), startNumber - 1);
  const currentNumber = startNumber - secondIndex;
  const frameInSecond = frame - secondIndex * fps;
  const beat = frameInSecond / fps; // 0..1 within the current second

  // Sweep hand makes one full clockwise turn every second, starting at 12.
  const sweepAngle = beat * 360;

  // The number pops slightly at the start of each second, then settles.
  const numberScale = interpolate(frameInSecond, [0, 3, fps], [1.18, 1, 0.98], {
    extrapolateLeft: "clamp",
    extrapolateRight: "clamp",
  });

  // Projector flicker: brightness wobbles a touch every frame.
  const flicker =
    0.9 + random(`flicker-${frame}`) * 0.12 + Math.sin(frame * 0.7) * 0.02;

  // After the count ends: a bright frame, then settle to black ("cue dot").
  const isTail = frame >= countFrames;
  const tailFrame = frame - countFrames;
  const flash = isTail
    ? interpolate(tailFrame, [0, 2, 10], [1, 1, 0], {
        extrapolateRight: "clamp",
      })
    : 0;

  // A single "cue dot" blips in the top-right on the last second, like the
  // changeover cue marks burned into the corner of old reels.
  const showCue = currentNumber <= 2 && frameInSecond < fps * 0.6 && !isTail;

  return (
    <AbsoluteFill style={{ backgroundColor: baseColor }}>
      {/* Aged base tone with uneven lighting across the frame. */}
      <AbsoluteFill
        style={{
          background: `radial-gradient(circle at 50% 45%, ${shade(
            baseColor,
            22
          )} 0%, ${baseColor} 60%, ${shade(baseColor, -14)} 100%)`,
        }}
      />

      <AbsoluteFill style={{ filter: `brightness(${flicker})` }}>
        <svg width={width} height={height}>
          {/* Outer + inner registration circles */}
          <circle
            cx={cx}
            cy={cy}
            r={radius}
            fill="none"
            stroke={inkColor}
            strokeWidth={6}
            opacity={0.85}
          />
          <circle
            cx={cx}
            cy={cy}
            r={radius * 0.78}
            fill="none"
            stroke={inkColor}
            strokeWidth={2}
            opacity={0.4}
          />

          {/* Full-frame crosshair lines */}
          <line
            x1={cx}
            y1={0}
            x2={cx}
            y2={height}
            stroke={inkColor}
            strokeWidth={3}
            opacity={0.8}
          />
          <line
            x1={0}
            y1={cy}
            x2={width}
            y2={cy}
            stroke={inkColor}
            strokeWidth={3}
            opacity={0.8}
          />

          {/* Swept wedge: the wiped-over area for this second. */}
          <path
            d={wedgePath(cx, cy, radius, -90, -90 + sweepAngle)}
            fill={inkColor}
            opacity={0.14}
          />

          {/* The sweep hand itself at the leading edge of the wipe. */}
          <line
            x1={cx}
            y1={cy}
            x2={cx + radius * Math.cos(rad(-90 + sweepAngle))}
            y2={cy + radius * Math.sin(rad(-90 + sweepAngle))}
            stroke={inkColor}
            strokeWidth={5}
            opacity={0.95}
          />

          {/* Center hub */}
          <circle cx={cx} cy={cy} r={10} fill={inkColor} />
        </svg>

        {/* The big number, masked to the inner circle feel via centering. */}
        <AbsoluteFill
          style={{
            justifyContent: "center",
            alignItems: "center",
          }}
        >
          <div
            style={{
              fontFamily:
                "Georgia, 'Times New Roman', 'DejaVu Serif', serif",
              fontSize: radius * 1.1,
              fontWeight: 700,
              color: inkColor,
              transform: `scale(${numberScale})`,
              lineHeight: 1,
              textShadow: `0 0 ${radius * 0.04}px rgba(0,0,0,0.4)`,
              fontVariantNumeric: "lining-nums",
            }}
          >
            {currentNumber}
          </div>
        </AbsoluteFill>

        {showCue ? (
          <div
            style={{
              position: "absolute",
              top: height * 0.1,
              right: width * 0.1,
              width: radius * 0.12,
              height: radius * 0.12,
              borderRadius: "50%",
              background: inkColor,
              opacity: 0.85,
            }}
          />
        ) : null}
      </AbsoluteFill>

      <Scratches />
      <FilmGrain />
      <Vignette />

      {/* End flash to white, then black. */}
      {flash > 0 ? (
        <AbsoluteFill
          style={{ backgroundColor: "#f8f4e8", opacity: flash }}
        />
      ) : null}
      {isTail && tailFrame >= 10 ? (
        <AbsoluteFill style={{ backgroundColor: "#000" }} />
      ) : null}
    </AbsoluteFill>
  );
};

const rad = (deg: number) => (deg * Math.PI) / 180;

/** SVG path for a pie wedge from angle a0 to a1 (degrees), clockwise. */
const wedgePath = (
  cx: number,
  cy: number,
  r: number,
  a0: number,
  a1: number
) => {
  const x0 = cx + r * Math.cos(rad(a0));
  const y0 = cy + r * Math.sin(rad(a0));
  const x1 = cx + r * Math.cos(rad(a1));
  const y1 = cy + r * Math.sin(rad(a1));
  const large = a1 - a0 > 180 ? 1 : 0;
  return `M ${cx} ${cy} L ${x0} ${y0} A ${r} ${r} 0 ${large} 1 ${x1} ${y1} Z`;
};

/** Lighten (positive) or darken (negative) a hex colour by an amount. */
const shade = (hex: string, amt: number) => {
  const n = parseInt(hex.replace("#", ""), 16);
  const clamp = (v: number) => Math.max(0, Math.min(255, v));
  const r = clamp(((n >> 16) & 0xff) + amt);
  const g = clamp(((n >> 8) & 0xff) + amt);
  const b = clamp((n & 0xff) + amt);
  return `rgb(${r}, ${g}, ${b})`;
};
