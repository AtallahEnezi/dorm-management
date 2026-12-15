import DormApp from '@/components/DormApp';
import { isAdminRequest } from '@/lib/auth';
import { loadRoomsFromSupabase } from '@/lib/supabase';
import type { RoomsMap } from '@/lib/types';

export const dynamic = 'force-dynamic';

export default async function HomePage() {
  let initialAdmin = false;
  let initialRooms: RoomsMap = {};
  let initialSynced = false;

  try {
    initialAdmin = await isAdminRequest();
    initialRooms = await loadRoomsFromSupabase(initialAdmin);
    initialSynced = true;
  } catch (err) {
    console.error('SSR load error:', err);
  }

  return (
    <DormApp
      initialRooms={initialRooms}
      initialAdmin={initialAdmin}
      initialSynced={initialSynced}
    />
  );
}

