# Cinema Countdown (Remotion)

An old-style "Academy leader" film countdown built with [Remotion](https://www.remotion.dev/).
It recreates the look of a vintage cinema countdown: a sweeping clock hand that
makes one full turn per second, concentric registration circles, full-frame
crosshairs, large serif numerals, plus film grain, scratches, dust, projector
flicker and a vignette. It ends on a white flash and cut to black.

## Run it

```bash
cd remotion
npm install

# Open the interactive studio
npm run dev

# Render to out/cinema-countdown.mp4
npm run render
```

## Customising

The composition is registered in `src/Root.tsx`. You can tweak:

- `START_NUMBER` — what number the count starts from (default `10`).
- `FPS` — frame rate (default `24` for a filmic feel).
- width / height — output resolution (default `1920x1080`).

Per-look props live in `cinemaCountdownSchema` in `src/CinemaCountdown.tsx`:

- `inkColor` — the colour of the lines and numbers.
- `baseColor` — the aged film base tone.

The reusable film-texture pieces are in `src/components/`
(`FilmGrain`, `Scratches`, `Vignette`).
