import { useEffect, useMemo, useState } from 'react';
import { AlertTriangle, CheckCircle2, Lock, RefreshCw } from 'lucide-react';
import type { Exam, ExamSite, SbdConfig, SbdSortMode, Student } from '../types/exam';
import { generateSbdPreview, sortStudentsBySbd } from '../utils/examAlgorithms';
import {
  defaultSbdForSite,
  getSitesForMode,
  normalizeExam,
  SITE_MAIN,
  SITE_YEN_SON,
} from '../utils/examDefaults';
import { ConfirmDialog } from './ConfirmDialog';

interface SbdPageProps {
  exam: Exam | null;
  students: Student[];
  onApplySbdBySite: (
    sbdBySite: Record<ExamSite, SbdConfig>,
    updatedStudents: Student[],
    appliedSites: ExamSite[]
  ) => Promise<void>;
}

export function SbdPage({ exam, students, onApplySbdBySite }: SbdPageProps) {
  const normalizedExam = useMemo(() => (exam ? normalizeExam(exam) : null), [exam]);
  const activeSites = useMemo(
    () => (normalizedExam ? getSitesForMode(normalizedExam.siteMode) : [SITE_MAIN, SITE_YEN_SON]),
    [normalizedExam]
  );

  const [siteConfigs, setSiteConfigs] = useState<Record<ExamSite, SbdConfig>>({
    [SITE_MAIN]: defaultSbdForSite(SITE_MAIN),
    [SITE_YEN_SON]: defaultSbdForSite(SITE_YEN_SON),
  });
  const [previewStudents, setPreviewStudents] = useState<Student[] | null>(null);
  const [unlockedSites, setUnlockedSites] = useState<Record<ExamSite, boolean>>({
    [SITE_MAIN]: false,
    [SITE_YEN_SON]: false,
  });
  const [siteFilter, setSiteFilter] = useState<'ALL' | ExamSite>('ALL');
  const [renumberTarget, setRenumberTarget] = useState<ExamSite | null>(null);

  useEffect(() => {
    if (normalizedExam?.sbdBySite) {
      setSiteConfigs({
        [SITE_MAIN]: { ...normalizedExam.sbdBySite[SITE_MAIN] },
        [SITE_YEN_SON]: { ...normalizedExam.sbdBySite[SITE_YEN_SON] },
      });
      setPreviewStudents(null);
      setUnlockedSites({
        [SITE_MAIN]: false,
        [SITE_YEN_SON]: false,
      });
      setSiteFilter('ALL');
    }
  }, [normalizedExam?.id]);

  const studentsMissingSite = useMemo(
    () => students.filter((s) => !s.site),
    [students]
  );

  const studentsBySite = useMemo(() => {
    return {
      [SITE_MAIN]: students.filter((s) => s.site === SITE_MAIN),
      [SITE_YEN_SON]: students.filter((s) => s.site === SITE_YEN_SON),
    };
  }, [students]);

  const updateSiteConfig = (site: ExamSite, patch: Partial<SbdConfig>) => {
    setSiteConfigs((prev) => {
      const next = {
        ...prev,
        [site]: { ...prev[site], ...patch },
      };
      if (previewStudents !== null) {
        setPreviewStudents(buildMergedPreview(students, next, activeSites));
      }
      return next;
    });
  };

  function buildMergedPreview(
    baseStudents: Student[],
    configs: Record<ExamSite, SbdConfig>,
    targets: ExamSite[]
  ): Student[] {
    const map = new Map<string, Student>();
    for (const s of baseStudents) {
      map.set(s.id, s);
    }
    for (const site of targets) {
      const siteList = baseStudents.filter((s) => s.site === site);
      const { students: generated } = generateSbdPreview(siteList, configs[site]);
      for (const gs of generated) {
        map.set(gs.id, gs);
      }
    }
    return baseStudents.map((s) => map.get(s.id) ?? s);
  }

  // Check potential duplicate SBD between sites under current preview/configs
  const crossSiteOverlap = useMemo(() => {
    if (activeSites.length < 2) return 0;
    const listToCheck = previewStudents ?? students;
    const mainCodes = new Set(
      listToCheck.filter((s) => s.site === SITE_MAIN && s.sbd).map((s) => s.sbd)
    );
    let overlap = 0;
    for (const s of listToCheck) {
      if (s.site === SITE_YEN_SON && s.sbd && mainCodes.has(s.sbd)) {
        overlap += 1;
      }
    }
    return overlap;
  }, [activeSites.length, previewStudents, students]);

  const displayedList = useMemo(() => {
    const base = previewStudents ?? students;
    const filtered =
      siteFilter === 'ALL' ? base : base.filter((s) => (s.site || '') === siteFilter);
    return sortStudentsBySbd(filtered);
  }, [previewStudents, students, siteFilter]);

  if (!normalizedExam) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Chưa chọn kỳ thi</p>
        <p className="mt-1 text-sm text-slate-500">
          Vui lòng chọn kỳ thi trước khi đánh số báo danh.
        </p>
      </div>
    );
  }

  if (students.length === 0) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white p-10 text-center">
        <p className="text-base font-medium text-slate-800">Kỳ thi chưa có danh sách học sinh</p>
        <p className="mt-1 text-sm text-slate-500">
          Vui lòng tải danh sách học sinh lên ở mục &ldquo;Danh sách học sinh&rdquo; trước khi tạo số báo danh.
        </p>
      </div>
    );
  }

  const handlePreviewSite = (site: ExamSite) => {
    setPreviewStudents((prev) => {
      const base = prev ?? students;
      const siteList = base.filter((s) => s.site === site);
      const { students: generated } = generateSbdPreview(siteList, siteConfigs[site]);
      const map = new Map(generated.map((s) => [s.id, s]));
      return base.map((s) => map.get(s.id) ?? s);
    });
  };

  const handlePreviewAllSites = () => {
    setPreviewStudents(buildMergedPreview(students, siteConfigs, activeSites));
  };

  const handleApplyOneSite = async (site: ExamSite) => {
    const siteList = students.filter((s) => s.site === site);
    const nextCfg: SbdConfig = {
      ...siteConfigs[site],
      confirmed: true,
      confirmedAt: new Date().toISOString(),
    };
    const { students: generated } = generateSbdPreview(siteList, nextCfg);
    const nextMap = {
      ...siteConfigs,
      [site]: nextCfg,
    };
    setSiteConfigs(nextMap);
    await onApplySbdBySite(nextMap, generated, [site]);
    setPreviewStudents(null);
    setUnlockedSites((prev) => ({ ...prev, [site]: false }));
  };

  const handleApplyAllActiveSites = async () => {
    const now = new Date().toISOString();
    const nextMap: Record<ExamSite, SbdConfig> = { ...siteConfigs };
    const updatedToSave: Student[] = [];

    for (const site of activeSites) {
      const cfg: SbdConfig = {
        ...siteConfigs[site],
        confirmed: true,
        confirmedAt: now,
      };
      nextMap[site] = cfg;
      const siteList = students.filter((s) => s.site === site);
      const { students: generated } = generateSbdPreview(siteList, cfg);
      updatedToSave.push(...generated);
    }

    setSiteConfigs(nextMap);
    await onApplySbdBySite(nextMap, updatedToSave, activeSites);
    setPreviewStudents(null);
    setUnlockedSites({ [SITE_MAIN]: false, [SITE_YEN_SON]: false });
  };

  const handleConfirmRenumber = () => {
    if (!renumberTarget) return;
    const site = renumberTarget;
    setRenumberTarget(null);
    setUnlockedSites((prev) => ({ ...prev, [site]: true }));
    handlePreviewSite(site);
  };

  return (
    <div className="space-y-6">
      {/* Header Info */}
      <div className="rounded-lg border border-slate-200 bg-white p-5">
        <div className="flex flex-wrap items-center justify-between gap-4">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Đánh số báo danh độc lập theo điểm thi
            </h2>
            <p className="mt-0.5 text-sm text-slate-500">
              Kỳ thi: <strong className="text-slate-800">{normalizedExam.name}</strong> · Tổng thí
              sinh: <strong className="font-mono-num text-slate-900">{students.length}</strong> · Mỗi
              thí sinh dùng chung 1 SBD cho tất cả các môn trong kỳ thi.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handlePreviewAllSites}
              className="rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              Xem trước tất cả điểm thi
            </button>
            <button
              type="button"
              onClick={handleApplyAllActiveSites}
              className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-4 py-2 text-xs font-medium text-white hover:bg-blue-950 whitespace-nowrap shrink-0"
            >
              <CheckCircle2 className="h-4 w-4" />
              Xác nhận áp dụng SBD toàn trường
            </button>
          </div>
        </div>

        {studentsMissingSite.length > 0 && (
          <div className="mt-4 flex items-start gap-2.5 rounded-md border border-amber-300 bg-amber-50 px-4 py-3 text-xs text-amber-900">
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-700" />
            <div>
              <strong>Có {studentsMissingSite.length} thí sinh chưa được gán Điểm thi.</strong> Các
              thí sinh chưa có Điểm thi sẽ chưa được đánh số báo danh tự động. Vui lòng cập nhật cột{' '}
              <em>Điểm thi</em> ở mục &ldquo;Danh sách học sinh&rdquo;.
            </div>
          </div>
        )}

        {crossSiteOverlap > 0 && (
          <div className="mt-3 flex items-start gap-2.5 rounded-md border border-red-300 bg-red-50 px-4 py-3 text-xs text-red-800">
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-red-700" />
            <div>
              <strong>Cảnh báo trùng SBD giữa hai điểm thi:</strong> Hiện có {crossSiteOverlap}{' '}
              SBD trùng nhau giữa <em>{SITE_MAIN}</em> và <em>{SITE_YEN_SON}</em>. Nên đặt tiền tố
              khác nhau (ví dụ <span className="font-mono-num">DC</span> /{' '}
              <span className="font-mono-num">YS</span>) hoặc dải số tách biệt (ví dụ{' '}
              <span className="font-mono-num">001</span> và <span className="font-mono-num">101</span>).
            </div>
          </div>
        )}
      </div>

      {/* Independent Site Config Panels */}
      <div className={`grid grid-cols-1 gap-5 ${activeSites.length > 1 ? 'xl:grid-cols-2' : ''}`}>
        {activeSites.map((site) => {
          const cfg = siteConfigs[site];
          const siteStudents = studentsBySite[site];
          const isConfirmed = Boolean(cfg.confirmed) && !unlockedSites[site];
          const start = Math.max(1, Number(cfg.startNumber) || 1);
          const digits = Math.max(1, Math.min(8, Number(cfg.digitCount) || 3));
          const sampleCode = `${cfg.prefix ?? ''}${String(start).padStart(digits, '0')}`;
          const endCode =
            siteStudents.length > 0
              ? `${cfg.prefix ?? ''}${String(start + siteStudents.length - 1).padStart(digits, '0')}`
              : sampleCode;

          return (
            <div key={site} className="rounded-lg border border-slate-200 bg-white p-5">
              <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3">
                <div>
                  <div className="text-xs font-semibold uppercase tracking-wide text-blue-900">
                    {site}
                  </div>
                  <div className="mt-0.5 text-xs text-slate-500">
                    Số thí sinh tại điểm thi:{' '}
                    <strong className="font-mono-num text-slate-900">{siteStudents.length}</strong>
                    {siteStudents.length > 0 && (
                      <>
                        {' '}
                        · Dự kiến:{' '}
                        <strong className="font-mono-num text-blue-900">
                          {sampleCode} → {endCode}
                        </strong>
                      </>
                    )}
                  </div>
                </div>

                {isConfirmed && (
                  <div className="flex items-center gap-2">
                    <span className="inline-flex items-center gap-1 text-xs font-medium text-emerald-700">
                      <Lock className="h-3.5 w-3.5" />
                      Đã khóa SBD
                    </span>
                    <button
                      type="button"
                      onClick={() => setRenumberTarget(site)}
                      className="inline-flex items-center gap-1 rounded border border-amber-300 bg-amber-50 px-2.5 py-1 text-xs font-medium text-amber-800 hover:bg-amber-100 whitespace-nowrap"
                    >
                      <RefreshCw className="h-3 w-3" />
                      Đánh số lại
                    </button>
                  </div>
                )}
              </div>

              <div className="mt-4 grid grid-cols-1 gap-3 sm:grid-cols-2">
                <div>
                  <label className="block text-xs font-medium text-slate-700">Tiền tố SBD</label>
                  <input
                    type="text"
                    disabled={isConfirmed}
                    value={cfg.prefix}
                    onChange={(e) =>
                      updateSiteConfig(site, { prefix: e.target.value.toUpperCase() })
                    }
                    placeholder={site === SITE_MAIN ? 'Ví dụ: trống hoặc DC' : 'Ví dụ: YS hoặc trống'}
                    className="mt-1 w-full rounded-md border border-slate-300 px-3 py-1.5 text-sm font-mono-num disabled:bg-slate-100 focus:border-blue-800 focus:outline-none"
                  />
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700">Số bắt đầu</label>
                  <input
                    type="number"
                    min={1}
                    disabled={isConfirmed}
                    value={cfg.startNumber}
                    onChange={(e) =>
                      updateSiteConfig(site, {
                        startNumber: Math.max(1, Number(e.target.value) || 1),
                      })
                    }
                    className="mt-1 w-full rounded-md border border-slate-300 px-3 py-1.5 text-sm font-mono-num disabled:bg-slate-100 focus:border-blue-800 focus:outline-none"
                  />
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700">Số chữ số</label>
                  <select
                    disabled={isConfirmed}
                    value={cfg.digitCount}
                    onChange={(e) =>
                      updateSiteConfig(site, { digitCount: Number(e.target.value) })
                    }
                    className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-sm font-mono-num disabled:bg-slate-100 focus:border-blue-800 focus:outline-none"
                  >
                    <option value={2}>2 chữ số (01)</option>
                    <option value={3}>3 chữ số (001)</option>
                    <option value={4}>4 chữ số (0001)</option>
                    <option value={5}>5 chữ số (00001)</option>
                  </select>
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700">Thứ tự sắp xếp</label>
                  <select
                    disabled={isConfirmed}
                    value={cfg.sortBy}
                    onChange={(e) =>
                      updateSiteConfig(site, { sortBy: e.target.value as SbdSortMode })
                    }
                    className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-sm disabled:bg-slate-100 focus:border-blue-800 focus:outline-none"
                  >
                    <option value="name">Theo tên (A → Z tiếng Việt)</option>
                    <option value="class_name">Theo lớp, rồi đến tên</option>
                    <option value="original">Theo danh sách ban đầu</option>
                  </select>
                </div>
              </div>

              {!isConfirmed && (
                <div className="mt-4 flex flex-wrap items-center justify-end gap-2 border-t border-slate-100 pt-3">
                  <button
                    type="button"
                    disabled={siteStudents.length === 0}
                    onClick={() => handlePreviewSite(site)}
                    className="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50"
                  >
                    Xem trước điểm này
                  </button>
                  <button
                    type="button"
                    disabled={siteStudents.length === 0}
                    onClick={() => handleApplyOneSite(site)}
                    className="inline-flex items-center gap-1.5 rounded-md bg-blue-900 px-3.5 py-1.5 text-xs font-medium text-white hover:bg-blue-950 disabled:opacity-50"
                  >
                    <CheckCircle2 className="h-3.5 w-3.5" />
                    Xác nhận SBD điểm này
                  </button>
                </div>
              )}
            </div>
          );
        })}
      </div>

      {/* Preview / Current SBD Table */}
      <div className="rounded-lg border border-slate-200 bg-white">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 px-5 py-3">
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              {previewStudents
                ? 'Bảng xem trước số báo danh (Chưa lưu)'
                : 'Danh sách số báo danh hiện tại'}
            </h3>
            <span className="font-mono-num text-xs text-slate-500">
              {displayedList.filter((s) => Boolean(s.sbd)).length} / {displayedList.length} thí
              sinh đã có SBD
            </span>
          </div>

          <div className="flex items-center gap-2">
            <label className="text-xs font-medium text-slate-600">Lọc điểm thi:</label>
            <select
              value={siteFilter}
              onChange={(e) => setSiteFilter(e.target.value as 'ALL' | ExamSite)}
              className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs focus:border-blue-800 focus:outline-none"
            >
              <option value="ALL">Tất cả điểm thi ({students.length})</option>
              <option value={SITE_MAIN}>
                {SITE_MAIN} ({studentsBySite[SITE_MAIN].length})
              </option>
              <option value={SITE_YEN_SON}>
                {SITE_YEN_SON} ({studentsBySite[SITE_YEN_SON].length})
              </option>
            </select>
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left text-sm">
            <thead className="border-b border-slate-200 bg-slate-50 text-xs font-medium text-slate-600">
              <tr>
                <th className="px-4 py-2.5 text-center">STT</th>
                <th className="px-4 py-2.5">Số báo danh</th>
                <th className="px-4 py-2.5">Họ và tên</th>
                <th className="px-4 py-2.5">Ngày sinh</th>
                <th className="px-4 py-2.5">Giới tính</th>
                <th className="px-4 py-2.5">Lớp</th>
                <th className="px-4 py-2.5">Điểm thi</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {displayedList.map((stu, idx) => (
                <tr key={stu.id} className="hover:bg-slate-50/70">
                  <td className="px-4 py-2 text-center font-mono-num text-xs text-slate-500">
                    {idx + 1}
                  </td>
                  <td className="px-4 py-2 font-mono-num text-sm font-semibold text-blue-900">
                    {stu.sbd || '—'}
                  </td>
                  <td className="px-4 py-2 font-medium text-slate-900">{stu.fullName}</td>
                  <td className="px-4 py-2 font-mono-num text-xs text-slate-700">
                    {stu.dob || '—'}
                  </td>
                  <td className="px-4 py-2 text-xs text-slate-700">{stu.gender || '—'}</td>
                  <td className="px-4 py-2 text-xs font-medium text-slate-800">
                    {stu.className || '—'}
                  </td>
                  <td className="px-4 py-2 text-xs font-medium text-slate-700">
                    {stu.site || <span className="text-red-600">Chưa có</span>}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      <ConfirmDialog
        open={Boolean(renumberTarget)}
        title={`Cảnh báo đánh số lại (${renumberTarget || ''})`}
        description="Số báo danh của điểm thi này đã được xác nhận. Việc đánh số lại sẽ thay đổi SBD của các thí sinh thuộc điểm thi này trên toàn bộ các môn."
        confirmLabel="Mở khóa để đánh số lại"
        onCancel={() => setRenumberTarget(null)}
        onConfirm={handleConfirmRenumber}
      />
    </div>
  );
}
