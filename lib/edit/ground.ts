/**
 * Makes the paper of a photographed or scanned signature see-through.
 *
 * The darkest of a pixel's three colours tells ink from paper: it is low for
 * black and blue ink, and for a red stamp as well, which is bright otherwise.
 */
export function clearGround(pixels: Uint8ClampedArray): void {
  const count = new Uint32Array(256);
  const darkest = (i: number) => Math.min(pixels[i], pixels[i + 1], pixels[i + 2]);
  let seen = 0;
  for (let i = 0; i < pixels.length; i += 4) {
    if (pixels[i + 3] === 0) continue;
    count[darkest(i)]++;
    seen++;
  }
  // Paper is most of the picture: its middle shade, grey on a dim photo.
  let paper = 0;
  for (let sum = 0; paper < 255 && sum < seen / 2; paper++) sum += count[paper];

  const [clear, solid] = [paper * 0.86, paper * 0.6];
  for (let i = 0; i < pixels.length; i += 4) {
    const share = Math.min(1, Math.max(0, (clear - darkest(i)) / Math.max(1, clear - solid)));
    pixels[i + 3] = Math.round(pixels[i + 3] * share);
  }
}
