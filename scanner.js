(() => {
  "use strict";

  function parsePartNo(payload, byPart, strict = false) {
    const text = StockImport.normalize(payload);
    const fields = text.split("{");
    const part = fields[1]?.trim();
    if (part || (strict && fields.length > 1)) return part || "";

    // A standalone code may be new to this stock list. For labelled text
    // such as "料號:ABC", require a match against the imported part numbers.
    if (fields.length === 1 && (byPart.has(text) ||
      (/[\p{L}\p{N}]/u.test(text) && !/[\s,;|:=\x00-\x1f]/.test(text)))) return text;

    // The sixth field is a bin. Exclude it even if it looks like a stock part.
    const searchable = fields.slice(0, 5).join("{");
    for (const token of searchable.split(/[{\s,;|]+/)) {
      if (token && byPart.has(token)) return token;
    }
    let found = "";
    for (const key of byPart.keys()) {
      if (!searchable.includes(key)) continue;
      if (found) return "";
      found = key;
    }
    return found;
  }

  function frameDecoder(video, frame) {
    const canvas = document.createElement("canvas");
    const ctx = canvas.getContext("2d", { willReadFrequently: true });
    const { BarcodeFormat, DecodeHintType } = ZXing;
    // The default multi-format reader tries linear barcodes before QR.
    // Prefer the label QR if both kinds are visible in the guide.
    const formats = [BarcodeFormat.CODE_128, BarcodeFormat.CODE_39, BarcodeFormat.EAN_13];
    const readers = [
      new ZXing.QRCodeReader(),
      new ZXing.MultiFormatOneDReader(new Map([[DecodeHintType.POSSIBLE_FORMATS, formats]]))
    ];

    return () => {
      const w = video.videoWidth, h = video.videoHeight;
      if (video.readyState < 2 || !w || !h || !frame.offsetWidth) return;
      // Undo object-fit: cover and include a small quiet zone around the guide.
      const scale = Math.min(w / video.clientWidth, h / video.clientHeight);
      const side = Math.min(w, h, Math.ceil(frame.offsetWidth * scale * 1.15));
      const size = Math.min(side, 800);
      if (canvas.width !== size || canvas.height !== size) canvas.width = canvas.height = size;
      const attempt = () => {
        const source = new ZXing.HTMLCanvasElementLuminanceSource(canvas);
        const bitmap = new ZXing.BinaryBitmap(new ZXing.HybridBinarizer(source));
        for (const reader of readers) {
          try {
            return reader.decode(bitmap).getText();
          } catch (error) {
            // Missing, blurry or incomplete codes are normal between frames.
            if (!(error instanceof ZXing.NotFoundException || error instanceof ZXing.FormatException ||
              error instanceof ZXing.ChecksumException)) throw error;
          }
        }
      };
      ctx.drawImage(video, (w - side) / 2, (h - side) / 2, side, side, 0, 0, size, size);
      const hit = attempt();
      if (hit !== undefined) return hit;
      // Wide 1D barcodes may extend past the square guide: retry on the whole visible frame.
      const fw = Math.min(w, 1000), fh = Math.round(h * fw / w);
      if (canvas.width !== fw || canvas.height !== fh) { canvas.width = fw; canvas.height = fh; }
      ctx.drawImage(video, 0, 0, w, h, 0, 0, fw, fh);
      return attempt();
    };
  }

  const noCamera = "找不到可用的相機。";
  function cameraError(error) {
    if (error.name === "NotAllowedError") return "無法使用相機：請允許相機權限後再試。";
    if (error.name === "NotFoundError" || error.name === "OverconstrainedError") return noCamera;
    return "相機無法啟動，請改用手動輸入料號。";
  }

  function attach({ byPart, open, close, onScan }) {
    const $ = id => document.getElementById(id);
    const dialog = $("scanDialog");
    const video = $("scanVideo");
    const torch = $("scanTorch");
    const status = $("scanStatus");
    const preview = $("scanPreview");
    let active;

    function stop() {
      if (!active) return;
      const { stream, timer } = active;
      active = null;
      clearInterval(timer);
      stream?.getTracks().forEach(track => track.stop());
      video.srcObject = null;
      torch.hidden = true;
      torch.disabled = false;
      torch.setAttribute("aria-pressed", "false");
    }

    function dismiss() {
      stop();
      if (dialog.hasAttribute("open")) close(dialog);
    }

    function fail(message) {
      stop();
      preview.hidden = true;
      status.textContent = message;
    }

    $("scanCancel").onclick = dismiss;
    dialog.oncancel = dismiss;
    dialog.onclose = () => {
      // A previous close event may arrive after the next tap.
      if (!dialog.hasAttribute("open")) stop();
    };
    document.addEventListener("visibilitychange", () => {
      if (document.hidden) dismiss();
    });
    window.addEventListener("pagehide", dismiss);

    torch.onclick = async () => {
      const session = active;
      if (!session?.track) return;
      const enabled = torch.getAttribute("aria-pressed") !== "true";
      torch.disabled = true;
      try {
        await session.track.applyConstraints({ advanced: [{ torch: enabled }] });
        if (session === active) torch.setAttribute("aria-pressed", String(enabled));
      } catch {
        if (session === active) status.textContent = "無法切換手電筒，仍可繼續掃描。";
      } finally {
        if (session === active) torch.disabled = false;
      }
    };

    $("scanPart").onclick = $("issueScan").onclick = async event => {
      const issue = event.currentTarget.id === "issueScan";
      $("scanHint").textContent = issue ? "只讀取供單第 2 欄料號，忽略儲位。" : "只讀取料號，儲位依匯入的庫存清單帶入。";
      if (dialog.hasAttribute("open")) return;
      preview.hidden = false;
      status.textContent = "正在啟動相機…";
      open(dialog);
      if (!window.isSecureContext || location.protocol === "file:") {
        return fail("相機需要 https 網站才能使用，請用網站開啟，或使用掃描槍直接輸入料號。");
      }
      if (!navigator.mediaDevices?.getUserMedia) return fail(noCamera);

      const session = {};
      active = session;
      try {
        const stream = await navigator.mediaDevices.getUserMedia({
          audio: false,
          video: { facingMode: { ideal: "environment" }, width: { ideal: 1920 }, height: { ideal: 1080 } }
        });
        // Permission can be granted after cancellation, even during another scan.
        if (session !== active) {
          stream.getTracks().forEach(track => track.stop());
          return;
        }
        session.stream = stream;
        const [track] = stream.getVideoTracks();
        if (!track) return fail(noCamera);
        session.track = track;
        track.onended = () => {
          if (session === active) fail(noCamera);
        };
        video.srcObject = stream;
        await video.play();
        if (session !== active) return;
        try {
          torch.hidden = !track.getCapabilities?.()?.torch;
        } catch { /* Torch support is optional. Keep scanning without it. */ }
        const decode = frameDecoder(video, $("scanFrame"));
        status.textContent = "請將 QR Code 或條碼對準掃描框";
        session.timer = setInterval(() => {
          if (session !== active || !dialog.hasAttribute("open")) return;
          let payload;
          try {
            payload = decode();
          } catch (error) {
            return fail(cameraError(error));
          }
          if (payload === undefined) return;
          const part = parsePartNo(payload, byPart, issue);
          if (!part) {
            status.textContent = "QR Code 內容無法辨識為料號";
            return;
          }
          dismiss();
          onScan(part);
        }, 200);
      } catch (error) {
        if (session === active) fail(cameraError(error));
      }
    };
  }

  globalThis.PartScanner = { parsePartNo, attach };
})();
