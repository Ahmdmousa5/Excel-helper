import { useEffect, useMemo, useState } from 'react';
import { onAuthStateChanged, User } from 'firebase/auth';
import { doc, getDoc } from 'firebase/firestore';
import { auth, db } from '../firebase';

export type UserRole = 'admin' | 'user';

interface UserProfileState {
  user: User | null;
  role: UserRole;
  isAdmin: boolean;
  loading: boolean;
}

const DEFAULT_ADMIN_EMAILS = new Set(['a.mousa@rewaa.com']);

export const useCurrentUserProfile = (): UserProfileState => {
  const [user, setUser] = useState<User | null>(auth.currentUser);
  const [role, setRole] = useState<UserRole>('user');
  const [loading, setLoading] = useState(true);

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, async (currentUser) => {
      setUser(currentUser);
      setRole('user');

      if (!currentUser) {
        setLoading(false);
        return;
      }

      try {
        const profile = await getDoc(doc(db, 'users', currentUser.uid));
        const storedRole = profile.data()?.role;
        if (storedRole === 'admin') setRole('admin');
      } catch (error) {
        console.warn('Unable to load user role, falling back to default role', error);
      } finally {
        setLoading(false);
      }
    });

    return unsubscribe;
  }, []);

  const isDefaultAdmin = !!user?.emailVerified && !!user.email && DEFAULT_ADMIN_EMAILS.has(user.email);
  const isAdmin = role === 'admin' || isDefaultAdmin;

  return useMemo(() => ({ user, role, isAdmin, loading }), [user, role, isAdmin, loading]);
};
