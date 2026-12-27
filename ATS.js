function applyResumeSelectionImmediately(job, resumeFile, selectEl = null) {
  if (!job) return;
  job.resumeFile = resumeFile;
  const compMap = job.resumeComparison || {};
  const entry = compMap[resumeFile];

  if (entry) {
    if (entry.score !== undefined) job.score = Number(entry.score);
    if (entry.missing_count !== undefined) job.missingSkillsCount = Number(entry.missing_count);
    if (Array.isArray(entry.jd_skills)) job.jdSkills = entry.jd_skills;
    if (Array.isArray(entry.jd_requirements)) job.jdRequirements = entry.jd_requirements;
  }

  const row = selectEl ? selectEl.closest("tr") : document.getElementById(`row-${job.id}`);
  if (row) {
    const scoreVal = Number(job.score || 0);
    const missingVal = Number(job.missingSkillsCount ?? 0);
    const isLow = scoreVal < 75.0;

    const scoreEl = row.querySelector(".score-big");
    if (scoreEl) {
      scoreEl.textContent = `${scoreVal.toFixed(1)}%`;
      scoreEl.classList.toggle("low", isLow);
    }

    const fillEl = row.querySelector(".progress-fill");
    if (fillEl) {
      fillEl.style.width = `${Math.max(0, Math.min(100, scoreVal))}%`;
      fillEl.classList.toggle("low", isLow);
    }

    const missingBadge = row.querySelector(".missing-count-badge");
    if (missingBadge) {
      missingBadge.textContent = missingVal === 0 ? "✓ 0 missing" : `⚠ ${missingVal} missing`;
      missingBadge.classList.toggle("zero-gap", missingVal === 0);
      missingBadge.classList.toggle("high-gap", missingVal >= 5);
    }
  } else {
    renderAll();
  }
}