/** Récupère le fichier PowerPoint ouvert (format compressé .pptx) via l'API Office « File ». */
export async function readOpenDocument(sliceSize = 4 * 1024 * 1024): Promise<{ bytes: Uint8Array; slices: number }> {
  const file = await new Promise<Office.File>((resolve, reject) => {
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize }, (res) => {
      if (res.status === Office.AsyncResultStatus.Succeeded) resolve(res.value);
      else reject(new Error(res.error?.message ?? 'getFileAsync a échoué'));
    });
  });

  try {
    const chunks: Uint8Array[] = [];
    for (let i = 0; i < file.sliceCount; i++) {
      const slice = await new Promise<Office.Slice>((resolve, reject) => {
        file.getSliceAsync(i, (res) => {
          if (res.status === Office.AsyncResultStatus.Succeeded) resolve(res.value);
          else reject(new Error(res.error?.message ?? `Lecture du segment ${i} impossible`));
        });
      });
      chunks.push(new Uint8Array(slice.data as number[]));
    }
    const total = chunks.reduce((n, c) => n + c.length, 0);
    const bytes = new Uint8Array(total);
    let offset = 0;
    for (const c of chunks) {
      bytes.set(c, offset);
      offset += c.length;
    }
    return { bytes, slices: file.sliceCount };
  } finally {
    file.closeAsync();
  }
}
