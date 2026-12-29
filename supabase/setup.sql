-- ============================================================================
-- 나라장터 변경계약 흐름 정리기 — Supabase 팀 클라우드 공유 초기 설정 SQL
-- ============================================================================
-- 사용 방법:
--   1. https://supabase.com 무료 계정 생성 → New Project 생성
--   2. 좌측 메뉴 SQL Editor → New query
--   3. 이 파일 전체 내용을 붙여넣기
--   4. 우측 하단 [Run] 버튼 클릭 (기본값: 비밀번호 없이 URL 접속 즉시 조회·편집 가능)
--   * 나중에 비밀번호를 걸고 싶으면 파일 하단 주석의 update 문을 실행하세요.
-- ============================================================================

create extension if not exists pgcrypto;

create table if not exists public.contract_workspaces (
  workspace_id text primary key,
  passcode_hash text not null default '',
  payload jsonb not null default '{"version":3,"docs":[],"groupTitles":{},"advancePayments":{},"consortiums":{}}'::jsonb,
  version bigint not null default 1,
  updated_by text not null default '',
  updated_at timestamptz not null default now()
);

-- 기존 테이블이 이미 있으면 기본값 보정
alter table public.contract_workspaces
  alter column passcode_hash set default '';

-- 직접 테이블 조회/수정 완전 차단 (아래 RPC 함수로만 접근 가능)
alter table public.contract_workspaces enable row level security;
revoke all on table public.contract_workspaces from anon, authenticated;

-- 1) 워크스페이스 불러오기 (passcode_hash가 비어 있으면 비밀번호 없이 즉시 통과)
create or replace function public.load_contract_workspace(
  p_workspace_id text,
  p_passcode text default ''
) returns jsonb
language plpgsql
security definer
set search_path = public, extensions
as $$
declare
  v_ws text := coalesce(nullif(trim(p_workspace_id), ''), 'default');
  rec public.contract_workspaces%rowtype;
begin
  select * into rec
  from public.contract_workspaces
  where workspace_id = v_ws;

  if not found then
    return jsonb_build_object('ok', false, 'error', 'WORKSPACE_NOT_FOUND');
  end if;

  if coalesce(rec.passcode_hash, '') <> ''
     and rec.passcode_hash <> extensions.crypt(coalesce(p_passcode, ''), rec.passcode_hash) then
    return jsonb_build_object('ok', false, 'error', 'INVALID_PASSCODE');
  end if;

  return jsonb_build_object(
    'ok', true,
    'workspace_id', rec.workspace_id,
    'payload', rec.payload,
    'version', rec.version,
    'updated_by', rec.updated_by,
    'updated_at', rec.updated_at
  );
end;
$$;

-- 2) 워크스페이스 저장하기 (passcode_hash가 비어 있으면 즉시 저장 + 동시 수정 충돌 감지)
create or replace function public.save_contract_workspace(
  p_workspace_id text,
  p_passcode text default '',
  p_payload jsonb default '{}'::jsonb,
  p_expected_version bigint default null,
  p_updated_by text default ''
) returns jsonb
language plpgsql
security definer
set search_path = public, extensions
as $$
declare
  v_ws text := coalesce(nullif(trim(p_workspace_id), ''), 'default');
  rec public.contract_workspaces%rowtype;
  v_new_ver bigint;
  v_new_at timestamptz;
begin
  select * into rec
  from public.contract_workspaces
  where workspace_id = v_ws
  for update;

  if not found then
    return jsonb_build_object('ok', false, 'error', 'WORKSPACE_NOT_FOUND');
  end if;

  if coalesce(rec.passcode_hash, '') <> ''
     and rec.passcode_hash <> extensions.crypt(coalesce(p_passcode, ''), rec.passcode_hash) then
    return jsonb_build_object('ok', false, 'error', 'INVALID_PASSCODE');
  end if;

  if p_expected_version is not null and rec.version <> p_expected_version then
    return jsonb_build_object(
      'ok', false,
      'error', 'VERSION_CONFLICT',
      'current_version', rec.version,
      'updated_by', rec.updated_by,
      'updated_at', rec.updated_at,
      'payload', rec.payload
    );
  end if;

  update public.contract_workspaces
  set payload = coalesce(p_payload, '{}'::jsonb),
      version = rec.version + 1,
      updated_by = left(coalesce(trim(p_updated_by), ''), 40),
      updated_at = now()
  where workspace_id = v_ws
  returning version, updated_at into v_new_ver, v_new_at;

  return jsonb_build_object(
    'ok', true,
    'version', v_new_ver,
    'updated_at', v_new_at
  );
end;
$$;

revoke all on function public.load_contract_workspace(text, text) from public;
revoke all on function public.save_contract_workspace(text, text, jsonb, bigint, text) from public;
grant execute on function public.load_contract_workspace(text, text) to anon, authenticated;
grant execute on function public.save_contract_workspace(text, text, jsonb, bigint, text) to anon, authenticated;

-- 기본 워크스페이스 생성 (비밀번호 없음: URL 접속 즉시 조회·편집 가능, 기존 payload 유지)
insert into public.contract_workspaces (workspace_id, passcode_hash)
values ('default', '')
on conflict (workspace_id) do update
  set passcode_hash = '';

-- ============================================================================
-- [선택] 나중에 비밀번호 보호를 켜고 싶을 때는 아래 주석(--)을 빼고 실행하세요.
-- ============================================================================
-- update public.contract_workspaces
-- set passcode_hash = extensions.crypt('원하는_비밀번호', extensions.gen_salt('bf'))
-- where workspace_id = 'default';
--
-- [선택] 다시 비밀번호를 해제하려면 아래를 실행하세요.
-- update public.contract_workspaces
-- set passcode_hash = ''
-- where workspace_id = 'default';
