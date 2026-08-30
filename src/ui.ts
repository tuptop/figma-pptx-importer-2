import { parsePptx } from "./parser";

const fileInput = document.getElementById("file-input") as HTMLInputElement;
const importBtn = document.getElementById("import-btn") as HTMLButtonElement;
const status = document.getElementById("status") as HTMLParagraphElement;
const dropZone = document.getElementById("drop-zone") as HTMLDivElement;
const browseLink = document.getElementById("browse-link") as HTMLElement;
const progressWrap = document.getElementById("progress-wrap") as HTMLDivElement;
const progressFill = document.getElementById("progress-fill") as HTMLDivElement;
const logPanel = document.getElementById("log-panel") as HTMLDivElement;
const logList = document.getElementById("log-list") as HTMLUListElement;

let selectedFile: File | null = null;
const logs: { level: string; message: string; slideIndex?: number }[] = [];

const showProgress = () => {
  progressWrap.classList.add("visible");
  progressFill.classList.add("indeterminate");
  progressFill.style.width = "0%";
};

const hideProgress = () => {
  progressWrap.classList.remove("visible");
  progressFill.classList.remove("indeterminate");
  progressFill.style.width = "0%";
};

const setProgress = (percent: number) => {
  progressFill.classList.remove("indeterminate");
  progressFill.style.width = `${Math.min(100, percent)}%`;
};

const setStatus = (msg: string, type: "normal" | "error" | "success" = "normal") => {
  status.textContent = msg;
  status.className = type === "error" ? "error" : type === "success" ? "success" : "";
};

const handleFile = (file: File) => {
  selectedFile = file;
  importBtn.disabled = false;
  hideProgress();
  setStatus(`✓ ${file.name} (${(file.size / 1024).toFixed(1)} KB)`);
};

browseLink.addEventListener("click", () => fileInput.click());
dropZone.addEventListener("click", () => fileInput.click());

dropZone.addEventListener("dragover", (e) => {
  e.preventDefault();
  dropZone.classList.add("drag-over");
});
dropZone.addEventListener("dragleave", () => dropZone.classList.remove("drag-over"));
dropZone.addEventListener("drop", (e) => {
  e.preventDefault();
  dropZone.classList.remove("drag-over");
  const file = e.dataTransfer?.files[0];
  if (file?.name.endsWith(".pptx")) handleFile(file);
  else setStatus("Пожалуйста, выберите файл .pptx", "error");
});

fileInput.addEventListener("change", (e) => {
  const file = (e.target as HTMLInputElement).files?.[0];
  if (file) handleFile(file);
});

// Ждём подтверждения от plugin sandbox что слайд обработан
const waitForAck = (): Promise<void> => {
  return new Promise((resolve, reject) => {
    const handler = (event: MessageEvent) => {
      const msg = event.data?.pluginMessage;
      if (!msg) return;
      if (msg.type === "slide-done") {
        window.removeEventListener("message", handler);
        resolve();
      }
      if (msg.type === "error") {
        window.removeEventListener("message", handler);
        reject(new Error(msg.message));
      }
    };
    window.addEventListener("message", handler);
  });
};

// Отображает накопленные логи в DOM
const showLogs = () => {
  if (!logPanel || !logList) return;
  logList.innerHTML = "";
  if (logs.length === 0) {
    logPanel.style.display = "none";
    return;
  }
  logs.forEach(log => {
    const li = document.createElement("li");
    const slideInfo = log.slideIndex !== undefined ? `Слайд ${log.slideIndex}: ` : "";
    li.textContent = `${slideInfo}${log.message}`;
    li.className = log.level; // 'info', 'warning', 'error'
    logList.appendChild(li);
  });
  logPanel.style.display = "block";
};

importBtn.addEventListener("click", async () => {
  if (!selectedFile) return;

  importBtn.disabled = true;
  fileInput.disabled = true;
  showProgress();
  setStatus("Открываем файл...");
  logs.length = 0; // очищаем логи перед новым импортом
  if (logPanel) logPanel.style.display = "none";

  try {
    // Сначала узнаём количество слайдов
    const slides = await parsePptx(
        selectedFile,
        () => {},
        (level, message, slideIndex) => {
          logs.push({ level, message, slideIndex });
        }
    );
    const total = slides.length;

    // Сообщаем plugin sandbox сколько будет слайдов
    parent.postMessage({ pluginMessage: { type: "start", total } }, "*");

    // Отправляем по одному слайду
    for (let i = 0; i < slides.length; i++) {
      const slide = slides[i];
      const percent = Math.round(((i + 1) / total) * 100);
      const typeCounts = slide.elements.reduce((acc: Record<string, number>, el: any) => { acc[el.type] = (acc[el.type] || 0) + 1; return acc; }, {});
      console.log(`[UI] Слайд ${i+1}: элементов всего=${slide.elements.length}`, typeCounts);

      setStatus(`Слайд ${i + 1} из ${total}...`);
      setProgress(percent - Math.round(50 / total));

      // Конвертируем Uint8Array в обычный массив для postMessage
      const slideData = {
        ...slide,
        elements: slide.elements.map((el: any) => {
          if (el.type === "image") {
            return { ...el, data: Array.from(el.data) };
          }
          return el;
        }),
      };

      parent.postMessage({ pluginMessage: { type: "slide", slide: slideData, index: i, total } }, "*");

      // Ждём пока Figma отрисует этот слайд
      await waitForAck();
      setProgress(percent);
    }

    parent.postMessage({ pluginMessage: { type: "finish" } }, "*");

  } catch (err) {
    console.error(err);
    hideProgress();
    setStatus(`Ошибка: ${(err as Error).message}`, "error");
    importBtn.disabled = false;
    fileInput.disabled = false;
    // Показываем логи даже при ошибке
    showLogs();
  }
});

// Финальные сообщения от plugin sandbox
window.onmessage = (event) => {
  const msg = event.data?.pluginMessage;
  if (!msg) return;

  if (msg.type === "log") {
    logs.push({
      level: msg.level,
      message: msg.message,
      slideIndex: msg.slideIndex,
    });
  }
  if (msg.type === "done") {
    setProgress(100);
    setTimeout(() => {
      hideProgress();
      setStatus(`✅ Готово! Импортировано ${msg.count} слайд(ов)`, "success");
      importBtn.disabled = false;
      fileInput.disabled = false;
      showLogs(); // показать логи после успешного завершения
    }, 400);
  }

  if (msg.type === "error") {
    hideProgress();
    setStatus(`Ошибка: ${msg.message}`, "error");
    importBtn.disabled = false;
    fileInput.disabled = false;
    showLogs(); // показать логи при ошибке
  }
};