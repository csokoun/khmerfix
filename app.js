Office.onReady(() => {
  const status = document.getElementById("status");
  const show = (msg) => (status.textContent = msg);
  const onlyJustified = () => document.getElementById("onlyJustified").checked;

  async function run(transform, scope, label) {
    show("កំពុងដំណើរការ...");
    try {
      const n = await runTransform(transform, scope, onlyJustified());
      show(`${label}: បានកែ ${n} កថាខណ្ឌ`);
    } catch (err) {
      show("កំហុស: " + err.message);
    }
  }

  document.getElementById("fixSel").onclick =
    () => run(fixKhmerText, "selection", "ដាក់ចំណុចបំបែក (ជ្រើស)");
  document.getElementById("fixDoc").onclick =
    () => run(fixKhmerText, "document", "ដាក់ចំណុចបំបែក (ឯកសារ)");
  document.getElementById("undoDoc").onclick =
    () => run(removeZWSP, "document", "លុបចំណុចបំបែក (ឯកសារ)");

  document.getElementById("applyFont").onclick = async () => {
    const font = document.getElementById("fontSelect").value;
    show("កំពុងដំណើរការ...");
    try {
      const n = await applyKhmerFont(font, "document", onlyJustified());
      show(`ប្តូរ Font ${font}: បានកែ ${n} កថាខណ្ឌ`);
    } catch (err) {
      show("កំហុស: " + err.message);
    }
  };
});
