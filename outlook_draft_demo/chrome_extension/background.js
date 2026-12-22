// Open the compose UI in a tab (a popup would close as soon as Outlook takes focus).
chrome.action.onClicked.addListener(() => {
  chrome.tabs.create({ url: chrome.runtime.getURL("ui.html") });
});
