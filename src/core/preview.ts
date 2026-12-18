import { metafileKind } from "./metafile";

// A preview picture (an OLE object's replacement image, an ActiveX control's snapshot) as a data:
// URI, typed by its own bytes: the part names these come under often carry no extension at all.

function sniff(b: Uint8Array): string | undefined {
  if (b.length >= 8 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return "image/png";
  if (b.length >= 3 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return "image/jpeg";
  if (b.length >= 4 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return "image/gif";
  if (b.length >= 2 && b[0] === 0x42 && b[1] === 0x4d) return "image/bmp";
  const kind = metafileKind(b);
  if (kind) return kind === "emf" ? "image/emf" : "image/wmf";
  const head = new TextDecoder().decode(b.subarray(0, 256)).trimStart();
  if (head.startsWith("<svg") || (head.startsWith("<?xml") && head.includes("<svg"))) return "image/svg+xml";
  return undefined;
}

/** The bytes as a data: URI, or undefined when they are no picture a page can show (a StarView
    metafile, an unknown format). */
export function previewDataUri(bytes: Uint8Array | undefined): string | undefined {
  if (!bytes?.length) return undefined;
  const mime = sniff(bytes);
  if (!mime) return undefined;
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return `data:${mime};base64,${btoa(bin)}`;
}
