let uploadedFile = "";

// ==========================================
// Upload File
// ==========================================

document.getElementById("uploadBtn").addEventListener("click", async () => {

    const fileInput = document.getElementById("pdfFile");

    if (fileInput.files.length === 0) {

        alert("Choose a PDF or Image");

        return;

    }

    const formData = new FormData();

    formData.append("file", fileInput.files[0]);

    try {

        const response = await fetch("/upload", {

            method: "POST",

            body: formData

        });

        const data = await response.json();

        if (!data.success) {

            alert("Upload failed!");

            return;

        }

        uploadedFile = data.filename;

        const extension = uploadedFile
            .split(".")
            .pop()
            .toLowerCase();

        // ----------------------------------
        // PDF Preview
        // ----------------------------------

        if (extension === "pdf") {

            renderPDF(data.pdf_url);

        }

        // ----------------------------------
        // Image Preview
        // ----------------------------------

        else {

            document.getElementById("pdf-container").innerHTML = `

                <div class="pdf-page">

                    <h3>Uploaded Image</h3>

                    <img
                        src="${data.pdf_url}"
                        class="uploaded-image"
                    >

                </div>

            `;

        }

        alert("File uploaded successfully!");

    }

    catch (err) {

        console.error(err);

        alert("Upload Error");

    }

});


// ==========================================
// OCR Processing
// ==========================================

document.getElementById("processBtn").addEventListener("click", async () => {

    if (!uploadedFile) {

        alert("Upload a file first.");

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

                filename: uploadedFile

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

        // =====================================
        // PDF OCR
        // =====================================

        if (data.text.includes("===== PAGE")) {

            const pages =
                data.text.split(/===== PAGE \d+ =====/);

            const pageNumbers =
                [...data.text.matchAll(/===== PAGE (\d+) =====/g)];

            pages.forEach((page, index) => {

                if (!page.trim()) return;

                const pageDiv =
                    document.createElement("div");

                pageDiv.className = "ocr-page";

                const title =
                    document.createElement("h3");

                title.innerText =
                    "Page " + pageNumbers[index][1];

                const content =
                    document.createElement("pre");

                content.innerText =
                    page.trim();

                pageDiv.appendChild(title);

                pageDiv.appendChild(content);

                container.appendChild(pageDiv);

            });

        }

        // =====================================
        // Image OCR
        // =====================================

        else {

            const pageDiv =
                document.createElement("div");

            pageDiv.className = "ocr-page";

            const title =
                document.createElement("h3");

            title.innerText = "Image OCR";

            const content =
                document.createElement("pre");

            content.innerText = data.text;

            pageDiv.appendChild(title);

            pageDiv.appendChild(content);

            container.appendChild(pageDiv);

        }

    }

    catch (err) {

        console.error(err);

        container.innerHTML =
            `<p style="color:red;">${err}</p>`;

    }

});


// ==========================================
// Download DOCX
// ==========================================

document.getElementById("downloadBtn").addEventListener("click", () => {

    window.location.href =
        "/static/output/reconstructed.docx";

});