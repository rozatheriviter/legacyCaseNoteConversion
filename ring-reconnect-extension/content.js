(function() {
    console.log("Ring Reconnect: Extension loaded.");

    function findAndClickReconnect() {
        // Broad search for potential buttons
        const candidates = document.querySelectorAll('button, div[role="button"], a[role="button"], span[class*="button"]');

        for (let el of candidates) {
            // Avoid clicking the same button repeatedly if the UI is slow to remove it
            if (el.dataset.ringReconnectClicked === "true") continue;

            // Check if the element is visible
            if (el.offsetParent === null) continue;

            // Check text content
            const text = el.innerText || el.textContent;
            if (text && text.toLowerCase().includes('reconnect')) {
                console.log("Ring Reconnect: Found reconnect button. Clicking.", el);

                // Mark as clicked to prevent loops
                el.dataset.ringReconnectClicked = "true";

                el.click();
                return true;
            }
        }
        return false;
    }

    // Use MutationObserver to watch for the button appearing dynamically
    const observer = new MutationObserver((mutations) => {
        findAndClickReconnect();
    });

    // Start observing
    observer.observe(document.body, {
        childList: true,
        subtree: true
    });

    // Run once immediately in case it's already there
    findAndClickReconnect();
})();
