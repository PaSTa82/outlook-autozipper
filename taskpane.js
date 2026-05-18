/* global document, Office, JSZip */

Office.onReady((info) => {
    if (info.host === Office.HostType.Outlook) {
        const dropZone = document.getElementById("drop-zone");

        // Drag & Drop Ereignisse steuern
        dropZone.addEventListener("dragover", (e) => {
            e.preventDefault();
            dropZone.classList.add("dragover");
        });

        dropZone.addEventListener("dragleave", (e) => {
            e.preventDefault();
            dropZone.classList.remove("dragover");
        });

        dropZone.addEventListener("drop", handleDrop);
    }
});

async function handleDrop(e) {
    e.preventDefault();
    const dropZone = document.getElementById("drop-zone");
    const statusMsg = document.getElementById("status-message");
    
    dropZone.classList.remove("dragover");
    updateStatus("Lese Ordnerstruktur...", "info");

    const zip = new JSZip();
    const items = e.dataTransfer.items;
    let promises = [];
    let folderName = "Archiv";

    if (!items || items.length === 0) {
        updateStatus("Keine Elemente erkannt.", "error");
        return;
    }

    // Durch alle abgelegten Elemente laufen
    for (let i = 0; i < items.length; i++) {
        const item = items[i].webkitGetAsEntry();
        if (item) {
            if (item.isDirectory && i === 0) {
                folderName = item.name; // ZIP nach dem ersten Hauptordner benennen
            }
            promises.push(traverseFileTree(item, "", zip));
        }
    }

    try {
        await Promise.all(promises);
        updateStatus("ZIP-Archiv wird komprimiert...", "info");

        // Generiere das ZIP im Arbeitsspeicher als Base64
        const base64Data = await zip.generateAsync({ type: "base64" });
        
        updateStatus("Hänge ZIP-Datei an E-Mail an...", "info");

        // Über die Office-API an die aktuelle E-Mail anhängen
        Office.context.mailbox.item.addFileAttachmentFromBase64Async(
            base64Data,
            `${folderName}.zip`,
            (result) => {
                if (result.status === Office.AsyncResultStatus.Succeeded) {
                    updateStatus(`Erfolgreich! "${folderName}.zip" wurde angehängt.`, "success");
                } else {
                    updateStatus("Fehler beim Anhängen: " + result.error.message, "error");
                }
            }
        );
    } catch (error) {
        updateStatus("Fehler bei der Verarbeitung: " + error.message, "error");
    }
}

// Rekursives Einlesen von Dateien und Ordnern
function traverseFileTree(item, path, zip) {
    return new Promise((resolve, reject) => {
        path = path || "";
        if (item.isFile) {
            item.file((file) => {
                zip.file(path + file.name, file);
                resolve();
            }, reject);
        } else if (item.isDirectory) {
            let dirReader = item.createReader();
            
            // Funktion zum Lesen aller Einträge (auch wenn es viele sind)
            const readEntries = () => {
                dirReader.readEntries(async (entries) => {
                    if (entries.length === 0) {
                        resolve();
                    } else {
                        let promises = [];
                        for (let i = 0; i < entries.length; i++) {
                            promises.push(traverseFileTree(entries[i], path + item.name + "/", zip));
                        }
                        try {
                            await Promise.all(promises);
                            readEntries(); // Weiterlesen falls verbleibende Einträge
                        } catch (err) {
                            reject(err);
                        }
                    }
                }, reject);
            };
            
            readEntries();
        }
    });
}

function updateStatus(text, className) {
    const statusMsg = document.getElementById("status-message");
    statusMsg.innerText = text;
    statusMsg.className = className;
}
