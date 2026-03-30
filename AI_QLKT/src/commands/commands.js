function insertGeneratedText(event) {
  Word.run(async (context) => {
    try {
      const prompt = "Hãy tạo một đoạn văn thú vị về kỹ thuật AI.";
      const generatedText = await fetch("http://localhost:11434/api/generate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ prompt, stream: false })
      })
        .then(r => r.json())
        .then(data => data.text || "")
        .catch(err => {
          console.error("Ollama request failed", err);
          return "";
        });

      if (generatedText) {
        context.document.body.insertParagraph(generatedText, Word.InsertLocation.end);
      }
      await context.sync();
    } catch (error) {
      console.error("Error inserting generated text", error);
    } finally {
      event.completed();
    }
  });
}
