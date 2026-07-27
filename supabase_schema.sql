create table if not exists public.jobs (
  job_id text primary key,
  job_name text not null,
  recruiter text,
  business_owner text,
  department text,
  location text,
  salary_range text,
  headcount integer default 1,
  priority text,
  status text,
  jd text,
  requirements text,
  created_at text,
  updated_at text
);

create table if not exists public.candidates (
  candidate_id text primary key,
  name text,
  job_id text references public.jobs(job_id) on delete set null,
  job_name text,
  recruiter text,
  stage text,
  source text,
  resume_file text,
  match_score integer,
  recommendation text,
  strengths text,
  risks text,
  summary text,
  evaluation_method text,
  extracted_text text,
  uploaded_at text,
  updated_at text
);

create index if not exists idx_candidates_job_id on public.candidates(job_id);
create index if not exists idx_candidates_recommendation on public.candidates(recommendation);
create index if not exists idx_candidates_stage on public.candidates(stage);

insert into storage.buckets (id, name, public)
values ('resumes', 'resumes', false)
on conflict (id) do nothing;
