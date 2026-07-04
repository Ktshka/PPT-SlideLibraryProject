import slideData from "./slideData.json";
import thumbData from "./thumbData.json"; 
/* global Office, PowerPoint */

// Наша локальная база данных слайдов для MVP
const SLIDES_DATABASE = [
  {
    id: "slide_1",
    title: "Титульный слайд (Маркетинг)",
    tags: ["титул", "маркетинг", "брендбук"],
    description: "Утвержденный стартовый слайд для презентаций маркетинговых отчетов."
  },
  {
    id: "slide_2",
    title: "Аналитика: График рынка",
    tags: ["аналитика", "тренды", "график"],
    description: "Шаблон слайда с линейным графиком и текстовым блоком для выводов."
  },
  {
    id: "slide_3",
    title: "Продуктовая команда: Итоги спринта",
    tags: ["продукт", "итоги", "спринт", "agile"],
    description: "Слайд со структурированными карточками для описания выполненных задач."
  }
];

Office.onReady((info) => {
  if (info.host === Office.HostType.PowerPoint) {
    // 1. Отрисовываем все слайды при запуске
    renderSlides(SLIDES_DATABASE);

    // 2. Настраиваем живой поиск по тегам и названиям
    const searchInput = document.getElementById("search-input");
    searchInput.addEventListener("input", (e) => {
      const query = e.target.value.toLowerCase().trim();
      
      const filteredSlides = SLIDES_DATABASE.filter(slide => {
        const matchTitle = slide.title.toLowerCase().includes(query);
        const matchTags = slide.tags.some(tag => tag.toLowerCase().includes(query));
        return matchTitle || matchTags;
      });
      
      renderSlides(filteredSlides);
    });
  }
});

// Функция для генерации карточек в интерфейсе
function renderSlides(slides) {
  const container = document.getElementById("slides-container");
  container.innerHTML = ""; // Очищаем контейнер

  slides.forEach((slide) => {
    const card = document.createElement("div");
    card.className = "card"; // Подключаем стиль карточки 300x300

    // Собираем внутреннюю структуру с точными классами
    card.innerHTML = `
      <img class="card-preview" src="data:image/png;base64,${thumbData.thumbnail}" alt="Preview" />
      <div class="card-header">
        <h3 class="card-title">${slide.name || 'Card title'}</h3>
        <button class="card-menu-btn">•••</button>
      </div>
      <div class="card-metadata">Additional metadata</div>
      <div class="card-tags">
        <span class="tag">#Title</span>
        <span class="tag">#Analytics</span>
        <span class="tag">#Games</span>
      </div>
      <button class="insert-btn" data-id="${slide.id}">Insert Slide</button>
    `;

    // Привязываем клик на кнопку вставки слайда
    const insertBtn = card.querySelector(".insert-btn");
    insertBtn.addEventListener("click", () => {
      handleInsertSlide(slide.id);
    });

    container.appendChild(card);
  });
}

// Функция для реальной вставки слайда
async function handleInsertSlide(slideId) {
  try {
    await PowerPoint.run(async (context) => {
      console.log("Пытаемся вставить слайд с ID:", slideId);
      
      // Вместо текста вставляем полноценный слайд из нашей Base64 строки
      context.presentation.insertSlidesFromBase64(slideData.base64);
      
      await context.sync();
      console.log("Слайд успешно добавлен!");
    });
  } catch (error) {
    console.error("Ошибка при вставке слайда:", error);
  }
}