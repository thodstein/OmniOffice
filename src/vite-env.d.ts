/// <reference types="vite/client" />

declare module 'nspell' {
  interface NSpellInstance {
    correct(word: string): boolean;
    suggest(word: string): string[];
    add(word: string, model?: string): NSpellInstance;
    remove(word: string): NSpellInstance;
    personal(dic: string): NSpellInstance;
  }
  export default function nspell(aff: string, dic?: string): NSpellInstance;
}

