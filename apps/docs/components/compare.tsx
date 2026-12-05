"use client";

import Image from "next/image";
import { useState } from "react";

/** Two renders of the same spec, one over the other, with a handle to wipe between them. */
export function Compare({
  before,
  after,
  beforeLabel,
  afterLabel,
  width,
  height,
}: {
  before: { src: string; alt: string };
  after: { src: string; alt: string };
  beforeLabel: string;
  afterLabel: string;
  width: number;
  height: number;
}) {
  const [split, setSplit] = useState(50);
  return (
    <figure className="vo-compare not-prose" style={{ ["--split" as string]: `${split}%` }}>
      <div className="vo-compare-frame" style={{ aspectRatio: `${width} / ${height}` }}>
        <Image src={after.src} alt={after.alt} fill sizes="(min-width: 1024px) 860px, 100vw" className="vo-compare-img" />
        <div className="vo-compare-before" aria-hidden={split === 0}>
          <Image src={before.src} alt={before.alt} fill sizes="(min-width: 1024px) 860px, 100vw" className="vo-compare-img" />
        </div>
        <div className="vo-compare-handle" aria-hidden />
        <span className="vo-compare-tag vo-compare-tag-l">{beforeLabel}</span>
        <span className="vo-compare-tag vo-compare-tag-r">{afterLabel}</span>
        <input
          type="range"
          min={0}
          max={100}
          value={split}
          onChange={(e) => setSplit(Number(e.target.value))}
          aria-label={`Wipe between ${beforeLabel.toLowerCase()} and ${afterLabel.toLowerCase()}`}
          className="vo-compare-range"
        />
      </div>
    </figure>
  );
}
