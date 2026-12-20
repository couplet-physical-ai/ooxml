// src/visio/isolated-request.ts
function requestIsolated(worker, request, messages) {
  return new Promise((resolve, reject) => {
    let finish = () => {
      clearTimeout(timer), worker.terminate();
    }, timer = setTimeout(() => {
      finish(), reject(new Error(messages.timeout));
    }, 2e4);
    worker.onerror = (event) => {
      event.preventDefault(), finish(), reject(new Error(messages.failed));
    }, worker.onmessage = ({ data }) => {
      finish(), resolve(data);
    };
    try {
      worker.postMessage(request);
    } catch (error) {
      finish(), reject(error);
    }
  });
}

export { requestIsolated };
