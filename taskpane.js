Office.onReady((info) => {
  if (info.host === Office.HostType.PowerPoint) {
    document.getElementById("insert-btn").onclick = insertHelloWorld;
  }
});

async function insertHelloWorld() {
  const status = document.getElementById("status");
  try {
    await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load("items");
      await context.sync();

      const firstSlide = slides.items[0];
      firstSlide.shapes.addTextBox("Hello World!", {
        left: 100,
        top: 100,
        width: 300,
        height: 60,
      });
      await context.sync();
    });
    status.textContent = "Text inserted successfully!";
  } catch (error) {
    status.textContent = "Error: " + error.message;
    status.style.color = "#d13438";
  }
}
