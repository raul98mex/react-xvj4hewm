import { createClient } from '@supabase/supabase-js'

const SUPABASE_URL = 'https://zemvvjslyuegdzqxhvsj.supabase.co'
const SUPABASE_KEY = 'sb_publishable_N9j1DSsJcQgAozewMwdGrQ_yK0GCgkM'

export const supabase = createClient(SUPABASE_URL, SUPABASE_KEY)