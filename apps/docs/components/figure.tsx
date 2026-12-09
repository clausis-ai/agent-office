import Image from "next/image";

import { cn } from "@/lib/cn";

/** A rendered page of a made file, with a caption. */
export function Figure({
  src,
  alt,
  width,
  height,
  caption,
  className,
}: {
  src: string;
  alt: string;
  width: number;
  height: number;
  caption?: string;
  className?: string;
}) {
  return (
    <figure className={cn("vo-figure not-prose", className)}>
      <div className="vo-sheet">
        <Image src={src} alt={alt} width={width} height={height} sizes="(min-width: 1024px) 720px, 100vw" />
      </div>
      {caption ? <figcaption>{caption}</figcaption> : null}
    </figure>
  );
}

/** A row of rendered pages. */
export function Renders({ children }: { children: React.ReactNode }) {
  return <div className="vo-renders not-prose">{children}</div>;
}
