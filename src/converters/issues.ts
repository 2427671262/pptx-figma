/**
 * Elements that could not be converted (or only partly), so the import can
 * say so instead of leaving gaps nobody notices. Reset per import.
 */
export interface ImportIssue { slide: number; name: string; type: string; error: string; fallback?: string }

let current: ImportIssue[] = [];
let slideIndex = 0;

export function resetIssues(): void { current = []; slideIndex = 0; videos = { imported: 0, posters: 0 }; }
export function setIssueSlide(n: number): void { slideIndex = n; }
export function reportIssue(issue: Omit<ImportIssue, 'slide'>): void {
  current.push({ slide: slideIndex, ...issue });
  console.warn(`Slide ${slideIndex}: ${issue.type} "${issue.name}" — ${issue.error}${issue.fallback ? ` (${issue.fallback})` : ''}`);
}
export function issues(): ImportIssue[] { return current.slice(); }

// Videos: counted, not listed one by one.
let videos = { imported: 0, posters: 0 };
export function noteVideo(imported: boolean): void { if (imported) videos.imported++; else videos.posters++; }
export function videoCounts(): { imported: number; posters: number } { return { ...videos }; }
