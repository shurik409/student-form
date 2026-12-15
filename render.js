const startButton = document.getElementById('startButton');
const progressBar = document.getElementById('progress');
const errorMessage = document.getElementById('error');
const done = document.getElementById('done');
const doneFolder = document.getElementById('doneFolder');

function setProgress(percent) {
    progressBar.setAttribute('aria-valuenow', String(percent));
    progressBar.style.width = `${percent}%`;
}

window.studentForm.onProgress(setProgress);
startButton.addEventListener('click', async () => {
    startButton.disabled = true;
    errorMessage.textContent = '';
    done.classList.add('hidden');
    doneFolder.textContent = '';
    setProgress(0);
    try {
        const folder = await window.studentForm.export(document.getElementById('link').value);
        doneFolder.textContent = `Путь к папкам факультетов: ${folder}`;
        done.classList.remove('hidden');
    } catch (error) {
        errorMessage.textContent = error.message.replace(/^Error invoking remote method '[^']+': Error: /, '');
    } finally {
        startButton.disabled = false;
    }
});
