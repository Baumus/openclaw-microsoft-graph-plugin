// esbuild substitutes references in the fixture bundle only. No global mutation.
const now = () => Number(process.env.PROOF_NOW);
export { now as "Date.now" };
