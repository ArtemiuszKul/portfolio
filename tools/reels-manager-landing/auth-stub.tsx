// Portfolio build: the landing only asks whether someone is signed in. Nobody is.
export function useAuth() {
  return { user: null, status: 'signed-out' as const };
}
