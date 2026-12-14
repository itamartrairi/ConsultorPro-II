import { inspectA1 } from "./a1";
self.onmessage = ({data}) => {
  try {
    const {cnpj, expires} = inspectA1(data.file, data.password);
    self.postMessage({cnpj, expires});
  } catch (e) {
    self.postMessage({error: (e as Error).message});
  }
};
