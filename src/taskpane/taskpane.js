import slidesCatalog from "./slideData.json";

Office.onReady((info) => {
  if (info.host === Office.HostType.PowerPoint) {
    // Инициализация интерфейса
    renderSlides(slidesCatalog);
    initSearch();
  }
});

/**
 * Отрисовка списка карточек слайдов
 * @param {Array} slides - Массив объектов слайдов из каталога
 */
function renderSlides(slides) {
  const container = document.getElementById("slides-container");
  if (!container) return;

  container.innerHTML = "";

  slides.forEach((slide) => {
    // Используем путь к превью прямо из каталога (slide.preview),
    // а не несуществующее поле slide.imageKey
    const previewSrc = slide.preview || "";

    // Формируем HTML для тегов
    const tagsHTML = slide.tags.map((tag) => `<span class="tag">${tag}</span>`).join("");

    const card = document.createElement("div");
    card.className = "card";
    card.innerHTML = `
      <img class="card-preview" src="${previewSrc}" alt="${slide.name}" />
      <div class="card-header">
        <h3 class="card-title">${slide.name}</h3>
        <button class="card-menu-btn">•••</button>
      </div>
      <div class="card-metadata">Размер: 16:9 • Слайдов: 1</div>
      <div class="card-tags">${tagsHTML}</div>
      <button class="insert-btn" data-url="${slide.fileUrl}">Insert Slide</button>
    `;

    // Привязка события вставки
    const insertBtn = card.querySelector(".insert-btn");
    insertBtn.addEventListener("click", async () => {
      await handleInsertSlide(slide.fileUrl, insertBtn);
    });

    container.appendChild(card);
  });
}

/**
 * Потоковая загрузка файла слайда (base64 .pptx) и вставка его в презентацию
 * через нативный PowerPoint API insertSlidesFromBase64.
 * @param {string} fileUrl - Относительный путь к файлу с Base64
 * @param {HTMLButtonElement} [buttonEl] - кнопка, вызвавшая вставку (для индикации состояния)
 */
async function handleInsertSlide(fileUrl, buttonEl) {
  const originalLabel = buttonEl ? buttonEl.textContent : null;

  try {
    if (buttonEl) {
      buttonEl.disabled = true;
      buttonEl.textContent = "Inserting...";
    }

    // Загружаем base64-содержимое .pptx файла со слайдом
    const response = await fetch(fileUrl);
    if (!response.ok) throw new Error(`HTTP error! status: ${response.status}`);

    const base64Data = (await response.text()).trim();

    // Вставка слайда через специализированный PowerPoint API.
    // ВАЖНО: base64Data здесь должен быть base64 всего .pptx файла,
    // содержащего один (или несколько) слайдов — а не SVG и не картинка.
    await PowerPoint.run(async (context) => {
      context.presentation.insertSlidesFromBase64(base64Data, {
        formatting: "UseDestinationTheme",
      });
      await context.sync();
    });

    console.log("Слайд успешно вставлен в презентацию.");
  } catch (error) {
    console.error("Ошибка при загрузке или вставке слайда:", error);
  } finally {
    if (buttonEl) {
      buttonEl.disabled = false;
      buttonEl.textContent = originalLabel;
    }
  }
}

/**
 * Инициализация компонента живого поиска
 */
function initSearch() {
  const searchInput = document.getElementById("search-input");
  if (!searchInput) return;

  searchInput.addEventListener("input", (e) => {
    const query = e.target.value.toLowerCase().trim();

    const filtered = slidesCatalog.filter((slide) => {
      const matchName = slide.name.toLowerCase().includes(query);
      const matchTags = slide.tags.some((tag) => tag.toLowerCase().includes(query));
      return matchName || matchTags;
    });

    renderSlides(filtered);
  });
}