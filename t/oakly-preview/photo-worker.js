/* Snow Log Pro photo worker (NK 12-05): decode -> 2560px -> stamp -> JPEG off the main thread. Generated from src/lib/stamp.ts + photos.ts. */
/** Burn a proof-of-service stamp into the photo itself: tag pill + time + GPS + site, bottom-left. */
function burnStamp(ctx, w, h, st) {
    const u = Math.max(w, h) / 1600; // scale with the photo
    const pad = Math.round(22 * u), fs = Math.round(26 * u), lh = Math.round(fs * 1.32);
    const font = (wt, sz) => `${wt} ${sz}px -apple-system, "SF Pro Text", "Helvetica Neue", Arial, sans-serif`;
    const bandH = pad * 2 + lh * st.lines.length + Math.round(fs * 1.5);
    const g = ctx.createLinearGradient(0, h - bandH - pad * 2, 0, h);
    g.addColorStop(0, "rgba(10,14,22,0)");
    g.addColorStop(0.45, "rgba(10,14,22,.55)");
    g.addColorStop(1, "rgba(10,14,22,.78)");
    ctx.fillStyle = g;
    ctx.fillRect(0, h - bandH - pad * 2, w, bandH + pad * 2);
    let y = h - pad - lh * st.lines.length - Math.round(fs * 0.9);
    // tag pill
    ctx.font = font(800, Math.round(fs * 0.82));
    const tw = ctx.measureText(st.tag).width + pad * 1.1, th = Math.round(fs * 1.35);
    ctx.fillStyle = st.color;
    const r = th / 2, x0 = pad, y0 = y - th + Math.round(fs * 0.25);
    ctx.beginPath();
    ctx.moveTo(x0 + r, y0);
    ctx.arcTo(x0 + tw, y0, x0 + tw, y0 + th, r);
    ctx.arcTo(x0 + tw, y0 + th, x0, y0 + th, r);
    ctx.arcTo(x0, y0 + th, x0, y0, r);
    ctx.arcTo(x0, y0, x0 + tw, y0, r);
    ctx.closePath();
    ctx.fill();
    ctx.fillStyle = "#fff";
    ctx.textBaseline = "middle";
    ctx.fillText(st.tag, x0 + pad * 0.55, y0 + th / 2 + 1);
    ctx.textBaseline = "alphabetic";
    y += Math.round(fs * 0.9);
    st.lines.forEach((l, i) => {
        ctx.font = font(i === 0 ? 700 : 500, i === 0 ? fs : Math.round(fs * 0.86));
        ctx.fillStyle = i === 0 ? "#fff" : "rgba(255,255,255,.88)";
        ctx.fillText(l, pad, y + lh * (i + 0.75));
    });
}

async function render(src, edge, q, st) {
  const s = Math.min(1, edge / Math.max(src.width, src.height));
  const w = Math.max(1, Math.round(src.width * s)), h = Math.max(1, Math.round(src.height * s));
  const c = new OffscreenCanvas(w, h), ctx = c.getContext("2d");
  ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, w, h); ctx.imageSmoothingQuality = "high"; ctx.drawImage(src, 0, 0, w, h);
  if (st) { try { burnStamp(ctx, w, h, st); } catch (e) {} }
  const b = await c.convertToBlob({ type: "image/jpeg", quality: q });
  if (b.type !== "image/jpeg") throw new Error("encode");
  return { buf: await b.arrayBuffer(), w, h };
}
self.onmessage = async (e) => {
  const { file, edge, q, thumb, stamp } = e.data;
  try {
    const bmp = await createImageBitmap(file, { imageOrientation: "from-image" });
    try { const full = await render(bmp, edge, q, stamp), th = await render(bmp, thumb, 0.7); self.postMessage({ ok: true, data: full.buf, thumbData: th.buf, w: full.w, h: full.h }, [full.buf, th.buf]); }
    finally { bmp.close(); }
  } catch (err) { self.postMessage({ ok: false, error: String(err) }); }
};
