import React from "react";
import { Composition } from "remotion";
import {
  CinemaCountdown,
  cinemaCountdownSchema,
} from "./CinemaCountdown";

const FPS = 24;
const START_NUMBER = 10;
const TAIL_FRAMES = 18; // flash + black after the count

export const RemotionRoot: React.FC = () => {
  return (
    <Composition
      id="CinemaCountdown"
      component={CinemaCountdown}
      durationInFrames={START_NUMBER * FPS + TAIL_FRAMES}
      fps={FPS}
      width={1920}
      height={1080}
      defaultProps={cinemaCountdownSchema}
    />
  );
};
