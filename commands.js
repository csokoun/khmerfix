// Ribbon commands: ត្រូវតែហៅ event.completed() ពេលរួចរាល់
function fixDocumentFromRibbon(event) {
  runTransform(fixKhmerText, "document")
    .catch((err) => console.error("Fix error:", err))
    .finally(() => event.completed());
}

function undoDocumentFromRibbon(event) {
  runTransform(removeZWSP, "document")
    .catch((err) => console.error("Undo error:", err))
    .finally(() => event.completed());
}

Office.actions.associate("fixDocumentFromRibbon", fixDocumentFromRibbon);
Office.actions.associate("undoDocumentFromRibbon", undoDocumentFromRibbon);
