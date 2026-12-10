const keyInput = document.getElementById("apiKey");
const modelInput = document.getElementById("model");
const status = document.getElementById("status");

chrome.storage.local.get(["openaiApiKey", "model"], (data) => {
  if (data.openaiApiKey) keyInput.value = data.openaiApiKey;
  if (data.model) modelInput.value = data.model;
});

document.getElementById("saveKey").addEventListener("click", async () => {
  const key = keyInput.value.trim();
  if (!key.startsWith("sk-")) {
    status.textContent = "Перевір API key. Він зазвичай починається з sk-.";
    return;
  }
  await chrome.storage.local.set({ openaiApiKey: key, model: modelInput.value });
  status.textContent = "Ключ і модель збережено локально в Chrome.";
});

document.getElementById("generate").addEventListener("click", async () => {
  const key = keyInput.value.trim();
  if (!key) {
    status.textContent = "Спочатку додай OpenAI API key.";
    return;
  }
  await chrome.storage.local.set({ openaiApiKey: key, model: modelInput.value });
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (!tab?.url?.startsWith("https://docs.google.com/presentation/")) {
    status.textContent = "Спочатку відкрий презентацію Google Slides.";
    return;
  }

  // HTML presentation view дає змогу прочитати текст усіх слайдів, якщо Google його надає.
  const match = tab.url.match(/\/presentation\/d\/([^/]+)/);
  if (!match) {
    status.textContent = "Не вдалося визначити ID презентації.";
    return;
  }
  const target = `https://docs.google.com/presentation/d/${match[1]}/htmlpresent`;
  status.textContent = "Відкриваю текстове представлення презентації…";
  await chrome.tabs.update(tab.id, { url: target });
});