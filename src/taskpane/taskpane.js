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
  container.innerHTML = ""; // Очищаем старые карточки

  if (slides.length === 0) {
    container.innerHTML = `<p style="color: #888; text-align: center; margin-top: 20px;">Ничего не найдено</p>`;
    return;
  }

  slides.forEach(slide => {
    // Собираем красивые плашки тегов
    const tagsHtml = slide.tags.map(tag => 
      `<span style="background: #e2e8f0; color: #4a5568; padding: 3px 8px; border-radius: 4px; font-size: 11px; margin-right: 5px; display: inline-block; margin-bottom: 5px;">#${tag}</span>`
    ).join("");

    // Создаем элемент карточки
    const card = document.createElement("div");
    card.style = "border: 1px solid #e2e8f0; border-radius: 8px; padding: 14px; margin-bottom: 16px; background: #fff; box-shadow: 0 1px 3px rgba(0,0,0,0.02);";
    
    card.innerHTML = `
      <h4 style="margin: 0 0 6px 0; color: #0078d4; font-size: 15px; font-weight: 600;">${slide.title}</h4>
      <p style="margin: 0 0 10px 0; font-size: 13px; color: #4a5568;">${slide.description}</p>
      <div style="margin-bottom: 12px;">${tagsHtml}</div>
      <button class="insert-btn" data-id="${slide.id}" style="background: #0078d4; color: white; border: none; padding: 8px 14px; border-radius: 6px; font-size: 12px; font-weight: 500; cursor: pointer; width: 100%;">Вставить в презентацию</button>
    `;

    // Вешаем обработчик события клика на кнопку вставки
    card.querySelector(".insert-btn").addEventListener("click", () => {
      handleInsertSlide(slide.id);
    });

    container.appendChild(card);
  });
}

// Функция-заглушка для будущей вставки слайда
async function handleInsertSlide(slideId) {
  try {
    await PowerPoint.run(async (context) => {
      // Пока что для проверки мы просто выведем уведомление внутри PowerPoint, что клик сработал
      console.log("Пытаемся вставить слайд с ID:", slideId);
      
      // Сюда на следующей неделе мы пропишем insertSlidesFromBase64
      // А пока добавим тестовый текст на текущий слайд
      Office.context.document.setSelectedDataAsync(
        `[Вставка слайда ${slideId} успешно перехвачена плагином]`,
        { coercionType: Office.CoercionType.Text }
      );
      
      await context.sync();
    });
  } catch (error) {
    console.error(error);
  }
}