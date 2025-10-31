let lastResults = [];

async function searchProduct() {
    const query = document.getElementById("searchInput").value.trim();
    const resultContainer = document.getElementById("resultContainer");
    resultContainer.innerHTML = "";

    if (!query) {
        resultContainer.innerHTML = "<p>Please enter a product name.</p>";
        return;
    }

    try {
        const response = await fetch(`http://127.0.0.1:5000/search?query=${encodeURIComponent(query)}`);
        const data = await response.json();

        if (!response.ok) {
            resultContainer.innerHTML = `<p>${data.message || data.error}</p>`;
            return;
        }

        // ✅ Remove completely empty or duplicate rows
        const cleanData = data.filter(
            (item, index, self) =>
                item["Product Name"] &&
                item["Product Name"].trim() !== "" &&
                index === self.findIndex(p => p["Product Name"] === item["Product Name"])
        );

        lastResults = cleanData;
        displayResults(cleanData);
    } catch (err) {
        resultContainer.innerHTML = `<p>Error: ${err.message}</p>`;
    }
}

// 🧩 Only add non-empty fields
function addField(label, value) {
    if (value && value.toString().trim() !== "") {
        return `<p><b>${label}:</b> ${value}</p>`;
    }
    return "";
}

function displayResults(products) {
    const resultContainer = document.getElementById("resultContainer");
    resultContainer.innerHTML = "";

    if (products.length === 0) {
        resultContainer.innerHTML = "<p>No products found.</p>";
        return;
    }

    // ⭐ BEST MATCH
    const bestMatch = products[0];
    const bestMatchDiv = document.createElement("div");
    bestMatchDiv.classList.add("card");
    bestMatchDiv.innerHTML = `
        <h3>⭐ Best Match: ${bestMatch["Product Name"]}</h3>
        ${addField("Vendor / Enterprise", bestMatch["Vendor / Enterprise"])}
        ${addField("Main Specs", bestMatch["Main Specs"])}
        ${addField("Smart Score (1–10)", bestMatch["Smart Score (1–10)"])}
        ${addField("Price (INR)", bestMatch["Price (INR)"])}
    `;
    resultContainer.appendChild(bestMatchDiv);

    // 🧾 OTHER PRODUCTS
    products.slice(1).forEach(p => {
        if (!p["Product Name"] || p["Product Name"].trim() === "") return;

        const div = document.createElement("div");
        div.classList.add("card");
        div.innerHTML = `
            <h3>${p["Product Name"]}</h3>
            ${addField("Vendor / Enterprise", p["Vendor / Enterprise"])}
            ${addField("Main Specs", p["Main Specs"])}
            ${addField("Smart Score (1–10)", p["Smart Score (1–10)"])}
            ${addField("Price (INR)", p["Price (INR)"])}
        `;
        resultContainer.appendChild(div);
    });
}

async function downloadReport() {
    if (lastResults.length === 0) {
        alert("Search for a product first!");
        return;
    }

    const response = await fetch("http://127.0.0.1:5000/report", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(lastResults)
    });

    if (!response.ok) {
        alert("Error generating report!");  
        return;
    }

    const blob = await response.blob();
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "Smart_Procurement_Report.docx";
    document.body.appendChild(a);
    a.click();
    a.remove();
}
