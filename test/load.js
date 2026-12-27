import { readFileSync } from 'node:fs';
import vm from 'node:vm';

/** GAS の .gs を、Google の service を差し替えた環境で読み込む。返り値から、中の関数を呼べる */
export function loadGas(path, services = {}) {
  const context = vm.createContext({ console: { log() {}, warn() {} }, ...services });
  vm.runInContext(readFileSync(new URL(`../${path}`, import.meta.url), 'utf8'), context);
  return context;
}

/** 別の環境で作られた配列と object を、比べられる形に直す */
export const plain = (value) => JSON.parse(JSON.stringify(value));
