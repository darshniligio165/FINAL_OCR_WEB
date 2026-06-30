let uploadedPDF = "";

document.getElementById("uploadBtn").addEventListener("click", async () => {

    const fileInput = document.getElementById("pdfFile");

    if (fileInput.files.length === 0) {
        alert("Choose a PDF");
        return;
    }

    const formData = new FormData();
    formData.append("file", fileInput.files[0]);

    const response = await fetch("/upload", {
        method: "POST",
        body: formData
    });

    const data = await response.json();

    if (data.success) {

        uploadedPDF = data.filename;

        renderPDF(data.pdf_url);

        alert("PDF uploaded successfully!");

    } else {

        alert("Upload failed!");

    }

});

document.getElementById("processBtn").addEventListener("click", async () => {

    if (uploadedPDF === "") {
        alert("Please upload a PDF first.");
        return;
    }

    const container = document.getElementById("doc-container");

    container.innerHTML = "<h3>⏳ Processing OCR...</h3>";

    try {

        const response = await fetch("/process", {
            method: "POST",
            headers: {
                "Content-Type": "application/json"
            },
            body: JSON.stringify({
                filename: uploadedPDF
            })
        });

        const data = await response.json();

        console.log(data);

        if (!data.success) {

            container.innerHTML =
                `<p style="color:red;">${data.error}</p>`;

            return;
        }

        container.innerHTML = "";

        const pages = data.text.split("===== PAGE ");

        pages.forEach(page => {

            if (page.trim() === "") return;

            const pageDiv = document.createElement("div");
            pageDiv.className = "ocr-page";

            const lines = page.split("\n");

            const pageNumber = lines.shift();

            const title = document.createElement("h3");
            title.innerText = "Page " + pageNumber.trim();

            const content = document.createElement("pre");
            content.innerText = lines.join("\n");

            pageDiv.appendChild(title);
            pageDiv.appendChild(content);

            container.appendChild(pageDiv);

        });

    }
    catch(err){

        console.error(err);

        container.innerHTML =
            `<p style="color:red;">${err}</p>`;

    }

});