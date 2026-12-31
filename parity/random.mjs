// Random choices that come out the same for the same seed.
export function randomSource(seed) {
  let state = seed
  const random = () => ((state = (state * 48271) % 2147483647) / 2147483647)
  const whole = (below) => Math.floor(random() * below)
  return {
    random,
    whole,
    pick: (list) => list[whole(list.length)],
    /** `text`, or nothing, with this chance of `text`. */
    maybe: (chance, text) => (random() < chance ? text : ''),
    /** `count` things made by `make`. */
    some: (count, make) => Array.from({ length: count }, (_, i) => make(i)),
  }
}

export const letters = (col) => (col < 26 ? '' : letters(Math.floor(col / 26) - 1)) + String.fromCharCode(65 + (col % 26))
