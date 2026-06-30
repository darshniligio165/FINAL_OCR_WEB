pdfjsLib.GlobalWorkerOptions.workerSrc =
    "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/2.16.105/pdf.worker.min.js";

async function renderPDF(url){

    const container = document.getElementById("pdf-container");

    container.innerHTML = "";

    try{

        const pdf = await pdfjsLib.getDocument(url).promise;

        console.log("Pages:", pdf.numPages);

        for(let pageNum = 1; pageNum <= pdf.numPages; pageNum++){

            const page = await pdf.getPage(pageNum);

            const wrapper = document.createElement("div");
            wrapper.className = "pdf-page";

            const title = document.createElement("h3");
            title.innerText = "Page " + pageNum;

            const canvas = document.createElement("canvas");

            wrapper.appendChild(title);
            wrapper.appendChild(canvas);

            container.appendChild(wrapper);

            const context = canvas.getContext("2d");

            const panelWidth =
                document.querySelector(".left-panel").clientWidth - 70;

            const viewport = page.getViewport({ scale: 1 });

            const scale = panelWidth / viewport.width;

            const scaledViewport = page.getViewport({
                scale: scale
            });

            canvas.width = scaledViewport.width;
            canvas.height = scaledViewport.height;

            await page.render({

                canvasContext: context,
                viewport: scaledViewport

            }).promise;

        }

    }

    catch(err){

        console.error(err);

    }

}
