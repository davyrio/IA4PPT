/** Marque de l'application, à sa couleur. */
export function Logo({ size = 22 }: { size?: number }) {
  return (
    <span
      className="inline-flex items-center justify-center rounded-md bg-brand-500 font-bold italic text-white"
      style={{ width: size, height: size, fontSize: size * 0.45, fontFamily: '"Arial Narrow", Arial, sans-serif' }}
      aria-hidden
    >
      IA
    </span>
  );
}
