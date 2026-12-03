export default class Lazy { static #secret = 7; static get value() { return Lazy.#secret ?? 0; } }
