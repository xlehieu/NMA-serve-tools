<script lang="ts">
  import { createMutation } from '@tanstack/svelte-query';
  import {
    getApiErrorMessage,
    getTeachingScheduleSubjects,
    updateTeachingSchedule
  } from '../../../lib/api/client';

  let previousWeek: File | undefined = $state();
  let currentWeek: File | undefined = $state();
  let lessons: { subject: string; className: string }[] = $state([]);
  let choices: string[] = $state([]);
  let mappings: Record<string, string> = $state({});

  const subjectsMutation = createMutation({ mutationFn: getTeachingScheduleSubjects });
  const updateMutation = createMutation({ mutationFn: updateTeachingSchedule });

  async function loadSubjects() {
    lessons = [];
    choices = [];
    mappings = {};
    $subjectsMutation.reset();
    $updateMutation.reset();
    if (!previousWeek || !currentWeek) return;

    const selectedFiles = { previousWeek, currentWeek };
    try {
      const result = await $subjectsMutation.mutateAsync(selectedFiles);
      if (previousWeek !== selectedFiles.previousWeek || currentWeek !== selectedFiles.currentWeek) return;
      lessons = result.lessons;
      choices = result.choices;
      mappings = Object.fromEntries(
        result.lessons.map((lesson) => [
          lessonKey(lesson.subject, lesson.className),
          lesson.subject
        ])
      );
    } catch {
      // Lỗi được hiển thị từ $subjectsMutation.
    }
  }

  async function submit(event: SubmitEvent) {
    event.preventDefault();
    if (!previousWeek || !currentWeek) return;
    $updateMutation.reset();

    try {
      const result = await $updateMutation.mutateAsync({
        previousWeek,
        currentWeek,
        subjectMappings: mappings
      });
      download(result, currentWeek.name.replace(/(\.xlsx?)$/i, ' - PPCT$1'));
    } catch {
      // Lỗi được hiển thị từ $updateMutation.
    }
  }

  function download(blob: Blob, name: string) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = name;
    link.click();
    URL.revokeObjectURL(url);
  }

  function lessonKey(subject: string, className: string) {
    return JSON.stringify([
      subject.trim().normalize('NFC').toUpperCase(),
      className.trim().normalize('NFC').toUpperCase()
    ]);
  }

  function isSuggestedSubject(choice: string, subject: string) {
    const currentSubject = subject.trim().normalize('NFC').toLocaleLowerCase('vi');
    return currentSubject.length > 0 && choice.normalize('NFC').toLocaleLowerCase('vi').includes(currentSubject);
  }
</script>

<h1 class="mb-2 text-3xl font-bold tracking-tight md:text-4xl">Cập nhật tiết PPCT</h1>
<p class="mb-7 leading-6 text-base-content/65">Đánh số tiết tuần mới từ tuần cũ theo từng môn học và lớp.</p>

{#if $subjectsMutation.isError}
  <div class="mb-5 alert alert-error alert-soft" role="alert">
    {getApiErrorMessage($subjectsMutation.error, 'Không đọc được danh sách môn học.')}
  </div>
{/if}
{#if $updateMutation.isError}
  <div class="mb-5 alert alert-error alert-soft" role="alert">
    {getApiErrorMessage($updateMutation.error, 'Không xử lý được lịch báo giảng.')}
  </div>
{/if}

<form class="grid gap-5" onsubmit={submit}>
  <div class="grid gap-5 sm:grid-cols-2">
    <label class="grid gap-2 text-sm font-semibold">
      Tệp Excel tuần cũ
      <input
        class="file-input"
        type="file"
        accept=".xls,.xlsx"
        required
        onchange={(event) => {
          previousWeek = event.currentTarget.files?.[0];
          loadSubjects();
        }}
      />
    </label>
    <label class="grid gap-2 text-sm font-semibold">
      Tệp Excel tuần mới
      <input
        class="file-input"
        type="file"
        accept=".xls,.xlsx"
        required
        onchange={(event) => {
          currentWeek = event.currentTarget.files?.[0];
          loadSubjects();
        }}
      />
    </label>

  </div>

  {#if $subjectsMutation.isPending}
    <p class="flex items-center gap-2 text-sm" role="status"><span class="loading loading-spinner loading-xs"></span> Đang đọc danh sách môn học…</p>
  {/if}

  {#if previousWeek && currentWeek && !$subjectsMutation.isPending && choices.length === 0}
    <p class="text-sm text-warning" role="status">Không tìm thấy danh sách tên môn trong sheet MonHoc của hai tệp.</p>
  {/if}

  {#if lessons.length}
    <div class="grid gap-4 pt-2">
      <h2 class="m-0 text-xl font-semibold">Đổi tên môn học</h2>
      {#each lessons as lesson}
        <label class="grid gap-2 text-sm font-semibold">
          Đổi tên môn cho {lesson.className} – {lesson.subject}
          <select class="select" bind:value={mappings[lessonKey(lesson.subject, lesson.className)]}>
            {#if !choices.includes(lesson.subject)}
              <option value={lesson.subject}>{lesson.subject} (môn hiện tại)</option>
            {/if}
            {#each choices as choice}
              <option value={choice} class:suggested-subject={isSuggestedSubject(choice, lesson.subject)}>{choice}</option>
            {/each}
          </select>
        </label>
      {/each}
    </div>
  {/if}

  <button
    class="btn btn-primary btn-lg justify-self-start"
    disabled={$updateMutation.isPending || $subjectsMutation.isPending || !previousWeek || !currentWeek}
  >
    {$updateMutation.isPending ? 'Đang xử lý…' : 'Cập nhật và tải Excel'}
  </button>
</form>

<style>
  option.suggested-subject {
    background-color: #dbeafe;
    color: #1e40af;
  }
</style>
