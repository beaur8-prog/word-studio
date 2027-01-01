declare module 'sax' {
  export function parser(strict: boolean, options: { strictEntities: boolean }): {
    onerror?: (error: Error) => void;
    ondoctype?: (value: string) => void;
    onopentag?: (tag: { name: string }) => void;
    onclosetag?: (name: string) => void;
    write(text: string): void;
    close(): void;
  };
}
