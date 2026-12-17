"""영어 화면의 문구: 한국어 문구 → 영어. slidelib_i18n.tr 이 쓴다.

열쇠는 코드에 적힌 한국어 문구 그대로다 ({이름} 자리 표시와 앞뒤 공백까지). 코드의 문구를 고치면 여기도 같이 고친다.
"""

EN = {
    '엑셀과 현재 덱 상태가 다릅니다 (엑셀에 없는 장표: {key}). 후보 엑셀을 다시 만들어 주세요.':
        'The Excel file and the current deck differ (slide not in the Excel file: {key}). Create the candidate Excel file again.',
    '대상 덱이 1개가 아닙니다: {decks}':
        'There is not exactly one target deck: {decks}',
    '{0}개 정리: {1:.1f}MB → {2:.1f}MB, 그대로 둔 파일 {3}':
        'Cleaned {0}: {1:.1f} MB → {2:.1f} MB, files left as they are {3}',
    '슬라이드 수가 달라짐: {0} → {1}':
        'Slide count changed: {0} → {1}',
    '{0}번 슬라이드 내용이 달라짐':
        'Slide {0} content changed',
    '{0}번: 대상이 아닌 슬라이드의 태그가 바뀜':
        '#{0}: tag of a non-target slide changed',
    '{0}번: 태그가 계획과 다름 {1}':
        'Slide {0}: tag differs from the plan {1}',
    '대장에 이 계획에 없는 슬라이드가 있습니다. 초기 등록은 빈 라이브러리에서만 실행합니다.':
        'The index has slides that are not in this plan. Initial registration runs only on an empty library.',
    '계획을 만든 뒤 덱이 바뀌었습니다. plan 부터 다시 실행해 주세요.':
        'The deck changed after the plan was made. Run again from plan.',
    '대상 폴더의 파일이 PowerPoint 에서 열려 있습니다. 닫고 다시 실행해 주세요.':
        'A file in the target folder is open in PowerPoint. Close it and run again.',
    '이어서 실행할 수 없습니다: 덱의 태그가 계획과 다릅니다 ({err})':
        "Cannot resume: the deck's tags differ from the plan ({err})",
    '이어서 실행: 덱 태그 확인됨, 이미 등록된 {0}건은 건너뜀':
        'Resuming: deck tags verified, skipped {0} already registered',
    '백업:':
        'Backup:',
    '임시 복사본 시험 실패 ({err}). 실제 덱은 수정하지 않았습니다.':
        'Temporary copy test failed ({err}). The actual deck was not modified.',
    '임시 복사본 시험 통과: 태그 {0}장, 내용 변화 없음':
        'Temporary copy test passed: {0} slides tagged, no content changes',
    '실제 덱 검증 실패 ({err}). 백업으로 되돌렸습니다.':
        'Actual deck check failed ({err}). Reverted from backup.',
    '실제 덱 태그 기록 및 검증 완료: {0}':
        'Tags written to the actual deck and verified: {0}',
    '{0}장, 백업 {backup}':
        '{0} slides, backup {backup}',
    '초기 등록':
        'Initial registration',
    '사용처.xlsx':
        'where-used.xlsx',
    '\n등록 {0}건 완료. 라이브러리 파일 검증 실패: {1}':
        '\nRegistered {0}. Library file check failed: {1}',
    '스캔 건너뜀:':
        'Scan skipped:',
    '없음':
        'None',
    '사용처 엑셀:':
        'Where-used Excel file:',
    '추출한 내용이 계획과 다름':
        'Extracted content differs from the plan',
    '\n이전 Rev 보관 {done}건, 실패 {0}':
        '\nPrevious Revs archived: {done}, failed: {0}',
    '대상 덱: {0}':
        'Target deck: {0}',
    '\n등록 {0}건, 태그 기록 {1}장, 이전 Rev {2}건':
        '\nRegistered: {0}, tags written: {1} slides, previous Revs: {2}',
    '덱 목록':
        'Deck list',
    '덱':
        'Deck',
    '슬라이드 수':
        'Slides',
    '다른 덱과 겹치는 슬라이드 수':
        'Slides shared with other decks',
    '크기(MB)':
        'Size (MB)',
    '수정일':
        'Modified',
    '재활용 후보':
        'Reuse candidates',
    '완전 동일':
        'Identical',
    '배치만 다름':
        'Layout differs only',
    '그룹':
        'Group',
    '사용 덱 수':
        'Decks using',
    '제목':
        'Title',
    '슬라이드 번호':
        'Slide number',
    '숨김':
        'Hidden',
    '일치 수준':
        'Match level',
    '전체 슬라이드':
        'All slides',
    '번호':
        'Number',
    '글자 수':
        'Characters',
    '그림 수':
        'Pictures',
    '전체 해시':
        'Full hash',
    '텍스트 해시':
        'Text hash',
    '건너뜀':
        'Skipped',
    '파일':
        'File',
    '사유':
        'Reason',
    '덱 {0}개, 슬라이드 {1}장, {elapsed:.1f}초, 건너뜀 {2}개 {skipped}':
        '{0} decks, {1} slides, {elapsed:.1f}s, skipped {2} {skipped}',
    '내용 있는 슬라이드 {0}장 → 고유 내용 {1}종':
        '{0} slides with content → {1} unique contents',
    '2개 이상 덱에서 쓰인 내용 {0}종 (해당 슬라이드 {1}장)':
        '{0} contents used in 2 or more decks ({1} slides)',
    '사용 덱 수 분포:':
        'Distribution of decks using:',
    '배치까지 완전 동일한 그룹:':
        'Groups identical down to layout:',
    '\n[덱별] 슬라이드 수 / 다른 덱과 겹치는 수':
        '\n[Per deck] slides / overlapping with other decks',
    '\n[가장 많이 재활용된 내용 15개]':
        '\n[15 most reused contents]',
    '  {0}개 덱  {1}':
        '  {0} decks  {1}',
    '\n제목은 같고 내용이 다른 것(개정 이력 후보): 제목 {0}개':
        '\nSame title, different content (revision history candidates): {0} titles',
    '지금 있는 곳과 같습니다.':
        'Same as the current location.',
    '라이브러리 폴더 안으로는 옮길 수 없습니다.':
        'Cannot move into the library folder.',
    '고른 폴더가 비어 있지 않습니다:\n{new}\n\n고른 폴더가 그대로 라이브러리 폴더가 되므로, 비어 있는 폴더를 고르세요. 폴더 고르기 창의 [새 폴더]로 만들어 골라도 됩니다.':
        'The selected folder is not empty:\n{new}\n\nThe selected folder becomes the library folder as it is, so choose an empty folder. You can also create one with [New folder] in the folder dialog.',
    '발표자료 폴더(스캔 폴더)와 겹칩니다:\n{scan}\n\n라이브러리의 1장짜리 원본 파일을 발표자료로 읽게 되므로, 라이브러리는 발표자료 폴더 밖에 둡니다.':
        "It overlaps the presentation folder (scan folder):\n{scan}\n\nThe library's one-slide source files would be read as presentations, so keep the library outside the presentation folder.",
    '\n\n닫은 뒤에 해 주세요.':
        '\n\nTry again after closing it.',
    'PowerPoint·엑셀에서 라이브러리의 파일을 열어 둔 것 같습니다:\n':
        'A library file seems to be open in PowerPoint or Excel:\n',
    "OneDrive 에만 있고 이 PC 에는 없는 파일이 {0}개 있습니다.\n라이브러리 폴더를 탐색기에서 오른쪽 클릭해 '이 장치에 항상 유지'로 받은 뒤에 옮기세요.":
        "{0} files are only on OneDrive and not on this PC.\nRight-click the library folder in File Explorer and choose 'Always keep on this device' to download them, then move it.",
    '멈췄습니다. 원래 라이브러리는 그대로입니다.':
        'Stopped. The original library is unchanged.',
    '복사한 파일이 원래 파일과 다릅니다: ':
        'The copied file differs from the original: ',
    'attrib 종료 코드 {0}':
        'attrib exit code {0}',
    '{a} {n}건':
        '{a} {n}',
    '덱 수정':
        'Deck edit',
    '백업 파일을 찾을 수 없습니다.':
        'Backup file not found.',
    '덱이 PowerPoint 에서 열려 있습니다. 백업으로 되돌리려면 덱을 닫고 다시 해 주세요.\n(열린 채로 한 교체·빼기는 PowerPoint 에서 Ctrl+Z 로 되돌릴 수 있습니다)':
        'The deck is open in PowerPoint. To revert to the backup, close the deck and try again.\n(Replacements or removals made while it was open can be undone with Ctrl+Z in PowerPoint)',
    '되돌리지 못했습니다 ({0})':
        'Could not undo ({0})',
    '{0} 의 백업으로 되돌림':
        'reverted to the backup of {0}',
    '. 되돌리기 전의 덱은 백업 {bak}':
        '. Deck before the undo: backup {bak}',
    '작업하는 사이에 덱이 바뀌어 덮어쓰지 않았습니다. 다시 스캔한 뒤 해 주세요':
        'The deck changed during the work, so it was not overwritten. Rescan and try again',
    '다른 프로그램(PowerPoint·OneDrive)이 파일을 사용 중입니다. 잠시 뒤 다시 해 주세요':
        'Another program (PowerPoint, OneDrive) is using the file. Try again in a moment',
    '슬라이드 확대':
        'Slide zoom',
    '구역 확대':
        'Section zoom',
    '요약 확대':
        'Summary zoom',
    '다른 덱에서도 쓸 슬라이드라면 [원본 열기]로 Zoom 을 지우고 다시 스캔하세요':
        'If the slide will be used in other decks, clear Zoom with [Open source file] and rescan',
    '마지막 사용 {day}':
        'last used {day}',
    '마지막 사용 {day} · 한도 맞춤':
        'Last used {day} · to fit limit',
    '{k} {0}개 {1:.0f}MB':
        '{k} {0} {1:.0f} MB',
    ' (한도 {0:g}GB)':
        ' (limit {0:g} GB)',
    '기한 지남':
        'Past retention period',
    '한도 맞춤':
        'Fit to limit',
    ' → 제외 보관':
        ' → removed-slide archive',
    '{k} {n}개':
        '{k} {n}',
    '라이브러리 {0}건, 덱 {1}개 스캔':
        'Library: {0} slides, {1} decks scanned',
    ', 건너뜀 {skipped}':
        ', skipped {skipped}',
    '\n[라이브러리에서 고쳤지만 아직 체크인하지 않은 것] {0}건 → checkin':
        '\n[Edited in the library but not checked in yet] {0} → checkin',
    '   {sid}  현재 Rev {rev}':
        '   {sid}  current Rev {rev}',
    '\n[교체 대상 덱] 구버전 {0}장, 덱에서 고친 것(로컬수정) {1}장':
        '\n[Updatable decks] Outdated: {0} slides, edited in deck: {1} slides',
    '   {st:<5} {0} #{idx}  {sid} r{rev} (최신 r{cur})  {1}':
        '   {st:<5} {0} #{idx}  {sid} r{rev} (latest r{cur})  {1}',
    '[교체 제외 덱] 구버전 {0}장 (덱 {1}개). 상세는 사용처.xlsx':
        '[Decks outside the update folders] Outdated: {0} slides ({1} decks). Details in where-used.xlsx',
    '라이브러리 파일이 없음':
        'Library file missing',
    '파일을 읽을 수 없음 ({0})':
        'Cannot read file ({0})',
    '슬라이드가 {0}장: 1장이어야 함':
        '{0} slides: must be 1',
    '체크인할 변경이 없습니다.':
        'No changes to check in.',
    '   건너뜀: {problem}':
        '   skipped: {problem}',
    '\n--apply 를 붙이면 위 내용대로 체크인합니다.':
        '\n--apply checks in the changes listed above.',
    '  {sid}: 이전 Rev {rev} 의 파일을 찾지 못해 이력 파일 없이 진행합니다':
        '  {sid}: file for previous Rev {rev} not found, continuing without a history file',
    '  {sid}: 저장 후 내용이 달라져 중단 (대장은 바꾸지 않음)':
        '  {sid}: content differs after saving, stopped (index not changed)',
    '\n체크인 {done}건 완료':
        '\nChecked in: {done}',
    "'{text}' 에 해당하는 덱이 {0}개입니다: {1}":
        "{0} decks match '{text}': {1}",
    '덱의 슬라이드가 구버전(r{0}) 기준이라 최신 r{rev} 와 충돌':
        "Conflict: the deck's slide is based on the outdated r{0}, but the latest is r{rev}",
    '라이브러리 파일도 고쳐진 상태(체크인 전)라 충돌':
        'Conflict: the library file was also edited (not checked in yet)',
    '같은 ID 가 이 덱에 여러 장: 첫 장만 반영':
        'Same ID on several slides in this deck: only the first is applied',
    '새 Rev 로 올릴 변경이 없습니다.':
        'No changes to raise as a new Rev.',
    '\n--apply 를 붙이면 위 슬라이드를 새 Rev 로 올립니다 (덱에는 태그만 갱신).':
        '\n--apply saves the slides above as new Revs (only the tags in the decks are updated).',
    '덱이 PowerPoint 에서 열려 있습니다. 닫고 다시 실행해 주세요.':
        'The deck is open in PowerPoint. Close it and run again.',
    '덱 검증 실패 ({err}). 백업으로 되돌렸습니다.':
        'Deck check failed ({err}). Reverted from backup.',
    '\n새 Rev {0}건 등록 (덱 백업: {bak})':
        '\nRegistered {0} new Revs (deck backup: {bak})',
    '읽기 전용으로 열려 있습니다':
        'Opened read-only',
    '그 사이에 덱이 바뀌었습니다. [다시 스캔] 후 다시 해 주세요':
        'The deck changed in the meantime. [Rescan] and try again',
    '교체할 구버전 슬라이드가 없습니다.':
        'No outdated slides to replace.',
    '교체할 슬라이드가 없습니다 (고른 것이 이미 최신입니다).':
        'No slides to replace (the selected ones are already the latest).',
    '   (교체 대상 폴더 밖의 덱)':
        '   (deck outside the update folders)',
    '   ※ PowerPoint 에 열려 있는 덱 — 닫지 않고 열린 문서에서 바꿉니다. 저장은 PowerPoint 가 하고, 되돌리기는 PowerPoint 의 Ctrl+Z 입니다':
        '   ※ Deck open in PowerPoint — changed in the open document without closing it. PowerPoint saves it; undo with Ctrl+Z in PowerPoint',
    '  ※ 이미 r{rev} 입니다 (같은 내용으로 다시 넣습니다)':
        '  ※ Already r{rev} (inserted again with the same content)',
    '  ※ 덱에서 고친 내용이 사라집니다':
        '  ※ Changes edited in the deck will be lost',
    "  ※ 최신 r{cur} 을 옛 r{rev} 로 되돌립니다. 그 뒤 이 장은 '구버전'으로 보입니다":
        "  ※ Reverts latest r{cur} to older r{rev}. This slide will then show as 'Outdated'",
    '  ※ {0}번 슬라이드의 링크가 끊어질 수 있습니다':
        '  ※ Links on slide {0} may break',
    '  ※ 라이브러리 파일이 체크인 전 상태':
        '  ※ Library file not checked in yet',
    '  ※ r{to} 의 파일이 보관되어 있지 않아 바꿀 수 없습니다':
        '  ※ The file for r{to} is not archived, so it cannot be replaced',
    '  ※ 확대/축소(Zoom) 포함: Zoom 이 가리키는 슬라이드가 이 덱에 없으면 PowerPoint 가 끊어 교체되지 않습니다':
        '  ※ Contains Zoom: if the slide the Zoom points to is not in this deck, PowerPoint breaks the link and it is not replaced',
    '\n바꿀 수 있는 슬라이드가 없습니다.':
        '\nNo slides can be replaced.',
    '\n덱 {0}개, 슬라이드 {1}장. --apply 를 붙이면 백업 후 교체합니다.':
        '\n{0} decks, {1} slides. --apply backs up and then replaces.',
    '\n{0}: 다른 곳에서 열려 있거나 PowerPoint 가 응답하지 않아 건너뜀':
        '\n{0}: skipped, open elsewhere or PowerPoint is not responding',
    '\n{0}: 마지막 스캔 뒤에 덱이 바뀌어 건너뜀. [다시 스캔] 후 다시 해 주세요':
        '\n{0}: skipped, the deck changed since the last scan. [Rescan] and try again',
    '{0}번: 교체 대상이 아닌 슬라이드가 달라짐':
        'Slide {0}: a slide that is not being replaced changed',
    '{0}번: 교체 결과가 라이브러리의 r{1} 과 다름':
        'Slide {0}: the replacement differs from library r{1}',
    '{0}번: {sid} 에는 다른 슬라이드로 가는 확대/축소(Zoom)가 있는데, 이 덱에는 그 슬라이드가 없어 PowerPoint 가 Zoom 링크와 그림을 끊습니다. {ZOOM_FIX}':
        'Slide {0}: {sid} has a Zoom to another slide, but that slide is not in this deck, so PowerPoint breaks the Zoom link and preview. {ZOOM_FIX}',
    '열린 문서의 결과가 미리 확인한 것과 다릅니다':
        'The result in the open document differs from the preview',
    '\n{0}: 바꾸지 못했습니다. PowerPoint 에서 Ctrl+Z 로 되돌려 주세요 ({1}). 바꾸기 전 상태의 백업: {bak}':
        '\n{0}: could not replace. Press Ctrl+Z in PowerPoint to undo ({1}). Backup of the state before replacing: {bak}',
    '\n{0}: 바꾸지 못했습니다. 덱은 그대로입니다 ({1})':
        '\n{0}: could not replace. The deck is unchanged ({1})',
    'PowerPoint 에 열린 문서에서 교체 (저장은 PowerPoint 가), ':
        'replaced in the document open in PowerPoint (PowerPoint saves), ',
    ', {where}백업 {bak}':
        ', {where}backup {bak}',
    ', 사용자가 고른 옛 Rev (최신 r{c})':
        ', older Rev chosen by the user (latest r{c})',
    '\n{0}: {1}장 교체 완료 — PowerPoint 에 열린 문서에서 바꿨습니다. 저장은 PowerPoint 가 합니다 (되돌리려면 PowerPoint 에서 Ctrl+Z. 바꾸기 전 상태의 백업: {bak})':
        '\n{0}: replaced {1} slides — replaced in the document open in PowerPoint. PowerPoint saves it (to undo, press Ctrl+Z in PowerPoint. Backup of the state before replacing: {bak})',
    '\n{0}: {1}장 교체 완료 (백업: {bak})':
        '\n{0}: replaced {1} slides (backup: {bak})',
    '\n교체 {done}장 완료':
        '\nReplaced {done} slides',
    '마지막 스캔 뒤에 덱이 바뀌었습니다. [다시 스캔] 후 다시 해 주세요.':
        'The deck changed after the last scan. [Rescan] and try again.',
    '덱에 없는 번호입니다: {bad}':
        'Not a slide number in the deck: {bad}',
    'PowerPoint 가 응답하지 않습니다. 잠시 뒤 다시 해 주세요 ({0})':
        'PowerPoint is not responding. Try again in a moment ({0})',
    '{0} 에서 {1}장을 지웁니다:':
        'Deleting {1} slides from {0}:',
    '   ※ PowerPoint 에 열려 있는 덱 — 닫지 않고 열린 문서에서 지웁니다. 저장은 PowerPoint 가 하고, 되돌리기는 PowerPoint 의 Ctrl+Z 입니다':
        '   ※ Deck open in PowerPoint — slides are deleted from the open document without closing it. PowerPoint saves, and undo is Ctrl+Z in PowerPoint',
    '  ※ {0}번 슬라이드에서 이 장으로 가는 링크가 끊어집니다':
        '  ※ The link from slide {0} to this slide will break',
    '라이브러리에 없음':
        'Not in the library',
    '\n--apply 를 붙이면 덱을 백업한 뒤 지웁니다. 라이브러리의 슬라이드는 그대로입니다.':
        '\n--apply backs up the deck, then deletes them. Slides in the library are unchanged.',
    '지우지 못했습니다. 덱은 그대로입니다 ({0})':
        'Could not delete. The deck is unchanged ({0})',
    '지운 뒤 남은 슬라이드가 예상과 다릅니다. PowerPoint 에서 Ctrl+Z 로 되돌려 주세요. 지우기 전 상태의 백업: {bak}':
        'The remaining slides after deleting are not as expected. Press Ctrl+Z in PowerPoint to undo. Backup of the state before deleting: {bak}',
    '#{0} ({1}장), PowerPoint 에 열린 문서에서 지움 (저장은 PowerPoint 가), 백업 {bak}':
        '#{0} ({1} slides), deleted in the document open in PowerPoint (PowerPoint saves), backup {bak}',
    '\n{0}: {1}장을 지웠습니다 — PowerPoint 에 열린 문서에서 지웠습니다. 저장은 PowerPoint 가 합니다 (되돌리려면 PowerPoint 에서 Ctrl+Z. 지우기 전 상태의 백업: {bak})':
        '\n{0}: deleted {1} slides — deleted in the document open in PowerPoint. PowerPoint saves it (to undo, press Ctrl+Z in PowerPoint. Backup of the state before deleting: {bak})',
    '덱이 다른 곳에서 열려 있거나 PowerPoint 가 응답하지 않습니다. 잠시 뒤 다시 해 주세요.':
        'The deck is open elsewhere, or PowerPoint is not responding. Try again in a moment.',
    '지운 뒤 남은 슬라이드가 달라져 덮어쓰지 않았습니다. 덱은 그대로입니다':
        'The remaining slides differ after deleting, so nothing was overwritten. The deck is unchanged',
    '#{0} ({1}장), 백업 {bak}':
        '#{0} ({1} slides), backup {bak}',
    '\n{0}: {1}장을 지웠습니다 (백업: {bak})':
        '\n{0}: deleted {1} slides (backup: {bak})',
    '라이브러리에 없는 ID 입니다: {unknown}':
        'ID not in the library: {unknown}',
    '  {sid}  Rev {0}  {1}   (사용처 {2}건, 덱 {3}개)':
        '  {sid}  Rev {0}  {1}   (where used: {2}, {3} decks)',
    '\n--apply 를 붙이면 위 슬라이드를 라이브러리에서 뺍니다. 파일은 _removed 폴더에 보관하고, 덱은 그대로 둡니다.':
        '\n--apply removes the slides above from the library. Files are kept in the _removed folder; decks are left as they are.',
    '  {sid}: PowerPoint 에서 열려 있어 건너뜀':
        '  {sid}: skipped, open in PowerPoint',
    'Rev {rev}, 파일 보관 {dest}':
        'Rev {rev}, files kept in {dest}',
    '\n제외 완료. 파일 보관 위치: {dest}':
        '\nRemoved. Files kept in: {dest}',
    '남길 ID 가 없음':
        'ID to keep not found',
    '지울 ID 가 없음':
        'ID to delete not found',
    '지울 ID 의 Rev 가 남길 ID 에 모두 있지 않음':
        'Not every Rev of the ID to delete exists in the ID to keep',
    '지울 ID 를 쓰는 덱이 있음':
        'A deck uses the ID to delete',
    '   건너뜀: {why}':
        '   skipped: {why}',
    '{keep} 와 같은 내용이라 뺌 (중복 정리)':
        'Removed: same content as {keep} (duplicate cleanup)',
    '. --apply 를 붙이면 정리합니다.':
        '. --apply cleans them up.',
    '\n지울 것 {0}개':
        '\nTo delete: {0}',
    '  {sid}: 제외한 기록이 없음':
        '  {sid}: no removal record',
    '  {sid}: 보관 파일을 찾을 수 없음 (_removed 폴더에서 지워졌을 수 있음)':
        '  {sid}: archived file not found (may have been deleted from the _removed folder)',
    '  {sid}: 같은 ID 가 이미 라이브러리에 있음':
        '  {sid}: the same ID is already in the library',
    '  {sid}  {0}   (제외한 때 {1})':
        '  {sid}  {0}   (removed {1})',
    '되살릴 슬라이드가 없습니다.':
        'No slides to restore.',
    '\n--apply 를 붙이면 위 슬라이드를 라이브러리로 되살립니다.':
        '\n--apply restores the slides above to the library.',
    '\n되살림 {0}건 완료':
        '\nRestored: {0}',
    ' 삭제함':
        ' deleted',
    ' (--apply 를 붙이면 삭제)':
        ' (--apply deletes them)',
    '현재 Rev 의 중복 사본 {n}개, {0:.0f}MB':
        '{n} duplicate copies of the current Rev, {0:.0f} MB',
    '\n--apply 를 붙이면 진행합니다.':
        '\n--apply proceeds.',
    '   (보관 파일 없음)':
        '   (no archived file)',
    '  {sid}  {0}   제외 {at}  {1}':
        '  {sid}  {0}   removed {at}  {1}',
    '폴더를 뺄 때 자동':
        'automatic when a folder is removed',
    '직접':
        'manual',
    '덱에서 고친 슬라이드. 다음 [다시 스캔] 때 자동으로 새 Rev 가 되므로 따로 할 일이 없습니다':
        'Slide edited in the deck. It becomes a new Rev automatically at the next [Rescan], so there is nothing to do',
    '자동으로 정할 수 없는 것: 구버전을 덱에서 고쳤거나, 두 덱이 같은 Rev 를 서로 다르게 고친 것. 현황 탭에서 정합니다':
        'Cannot be decided automatically: an outdated slide edited in a deck, or two decks that edited the same Rev differently. Decide in the Status tab',
    '구버전 ':
        'Outdated ',
    '(제목없음)':
        '(untitled)',
    'SlideLib — 슬라이드 라이브러리':
        'SlideLib — slide library',
    '⟳ 다시 스캔':
        '⟳ Rescan',
    '스캔 폴더의 덱을 다시 읽어 새 슬라이드·고친 슬라이드를 등록하고 태그를 적습니다 (F5). 무엇을 할지 먼저 보여 주고 확인을 받습니다.':
        'Re-reads the decks in the scan folders, registers new and edited slides, and writes tags (F5). Shows what it will do first and asks for confirmation.',
    '제외한 슬라이드, 사용처 엑셀, 라이브러리 폴더, 덱이 바뀌었는지 다시 확인':
        'Re-check removed slides, the where-used Excel file, the library folder, and whether decks changed',
    '제외한 슬라이드…':
        'Removed slides…',
    '사용처 엑셀 열기':
        'Open where-used Excel file',
    '라이브러리 폴더 열기':
        'Open library folder',
    '덱이 바뀌었는지 다시 확인':
        'Re-check whether decks changed',
    'PowerPoint 없이 읽기만 합니다 (몇 초)':
        'Read-only, without PowerPoint (a few seconds)',
    ' — 확인하는 중…':
        ' — checking…',
    '  (마지막 확인 {0})':
        '  (last checked {0})',
    '화면 색':
        'Theme',
    'Windows 설정을 따름':
        'Follow Windows settings',
    '밝게':
        'Light',
    '어둡게':
        'Dark',
    '설정: 스캔 폴더, 분류·등록 규칙, 용량·보관':
        'Settings: scan folders, category and registration rules, storage and retention',
    'PowerPoint 옆에 세워 두는 좁은 창으로 바꿉니다. 항상 위에 떠 있고, 더블클릭하면 열린 덱에 바로 넣습니다.':
        'Switches to a narrow window to keep next to PowerPoint. Stays on top; double-click inserts into the open deck.',
    '덱 빌더':
        'Deck Builder',
    '현황':
        'Status',
    '라이브러리: {0} ({1})   |   슬라이드 {2} · 덱 {n_decks} · 스캔 {3}   |   구버전 사용: 교체 대상 덱 {n_stale}장, 교체 제외 덱 {n_other}장':
        'Library: {0} ({1})   |   Slides {2} · Decks {n_decks} · Scan {3}   |   Outdated in use: {n_stale} slides in updatable decks, {n_other} slides in decks outside the update folders',
    '아직 안 함':
        'Not yet',
    '   |   확인이 필요한 것 {n_conflict}건':
        '   |   {n_conflict} need checking',
    '현황 ({0})':
        'Status ({0})',
    '이 덱 r{rev} → 최신 r{0}   [{1}]':
        'This deck r{rev} → latest r{0}   [{1}]',
    '{star}{sid}   Rev {0}   사용 덱 {1}{shape}\n{2}':
        '{star}{sid}   Rev {0}   used in {1} decks{shape}\n{2}',
    '구버전 R{at_rev:02d}':
        'Outdated R{at_rev:02d}',
    '{uses}개':
        '{uses}×',
    ' 외 {0}':
        ' and {0} more',
    '{n}곳':
        '{n} places',
    'R{r:02d} {n}개':
        'R{r:02d} {n}×',
    '{0}개버전':
        '{0} Revs',
    '{sid} · {0}\n라이브러리 용량 {1}':
        '{sid} · {0}\nLibrary size {1}',
    '\n메모: {0}':
        '\nNote: {0}',
    '\n키워드: {0}':
        '\nKeywords: {0}',
    ' (제안)':
        ' (suggested)',
    '\n역할: {0}':
        '\nRole: {0}',
    '\n형태: {0}':
        '\nType: {0}',
    '\n이 덱의 {twin} 도 같은 ID 입니다':
        '\n{twin} in this deck has the same ID',
    '\n이 Rev(r{at_rev})를 쓰는 곳: 모든 덱에서 {uses}개':
        '\nThis Rev (r{at_rev}) is used {uses}× across all decks',
    '\nRev {0}개':
        '\n{0} Revs',
    ' · 쓰이고 있는 옛 Rev: ':
        ' · older Revs in use: ',
    '같은 덱 {twin} 에 이 ID 의 원래 내용이 그대로 있는데, 이 장은 내용이 다릅니다. PowerPoint 에서 복제하면 태그(ID)도 함께 복제되므로, 복제해서 다른 내용으로 고친 장이면 오른쪽 클릭 → [새 ID 로 만들기], 같은 장표를 고친 것이면 [새 Rev 로 올리기]':
        "{twin} in the same deck still has the original content of this ID, but this slide's content differs. Duplicating in PowerPoint also duplicates the tag (ID). If you edited a duplicate into different content, right-click → [Create as new ID]; if it is an edit of the same slide, [Save as new Rev]",
    '옛 판을 이 덱에서 고친 것이라 자동으로 정하지 않았습니다. 오른쪽 클릭 → 새 Rev 로 올리기 / 새 ID 로 만들기':
        'Not set automatically because an older Rev was edited in this deck. Right-click → Save as new Rev / Create as new ID',
    '이 덱에서 고친 것. 다음 스캔 때 새 Rev 가 됩니다':
        'Edited in this deck. Becomes a new Rev at the next scan',
    '이 덱에 든 것이 라이브러리 최신이 아닙니다 (오른쪽 사용처 표에서 교체)':
        "What is in this deck is not the library's latest (replace in the where-used table on the right)",
    '덱에서 고친 것 중 자동으로 정하지 못한 것이 이 폴더에 있습니다. 그 덱을 골라 오른쪽 클릭으로 정합니다':
        'This folder has decks edited in a way that could not be assigned automatically. Select that deck and decide by right-clicking',
    '이 폴더의 덱에서 고친 것. 다음 스캔 때 새 Rev 가 됩니다':
        'Edited in a deck in this folder. Becomes a new Rev at the next scan',
    '이 폴더의 덱에 든 것이 라이브러리 최신이 아닙니다 (오른쪽 사용처 표에서 교체)':
        "What is in decks in this folder is not the library's latest (replace in the where-used table on the right)",
    '이 슬라이드의 옛 Rev 가 든 덱이 있습니다 (오른쪽 사용처 표에서 교체)':
        'Some decks contain an older Rev of this slide (replace in the where-used table on the right)',
    '#{index} · {sid} · 이 덱에 든 것':
        '#{index} · {sid} · In this deck',
    '#{index} · {sid} · r{rev} 을 이 덱에서 고친 모습 ({0})':
        '#{index} · {sid} · r{rev} as edited in this deck ({0})',
    ' · 라이브러리 최신 r{0}':
        ' · Library latest r{0}',
    '오랫동안 어느 덱에서도 쓰이지 않아 라이브러리에서 뺀 슬라이드({0})와 내용이 같습니다. 이 덱은 그보다 오래된 것이라 다시 등록하지 않습니다. 새 덱에 넣어 쓰면 다시 등록됩니다. 되살리려면 [제외한 슬라이드…].':
        'Same content as a slide ({0}) that was removed from the library because no deck used it for a long time. This deck is older than that, so it is not registered again. It is registered again if you put it into a new deck. To bring it back, use [Removed slides…].',
    '라이브러리에서 직접 제외한 슬라이드({0})와 내용이 같아 다시 등록하지 않습니다. 되살리려면 [제외한 슬라이드…]에서 고르세요.':
        'Same content as a slide you removed from the library ({0}), so it is not registered again. To restore it, pick it in [Removed slides…].',
    '이 덱의 {0} 을 복제해 고친 장으로 보입니다 (PowerPoint 의 복제는 숨은 태그도 복제합니다). [다시 스캔]하면 원본의 새 Rev 나 충돌이 아니라 별개의 새 슬라이드로 등록됩니다. 같은 장표를 고친 것이었다면 등록된 뒤 [합치기…]로 원본에 이으면 됩니다.':
        "This looks like a slide edited from a duplicate of {0} in this deck (PowerPoint's duplicate also copies hidden tags). On [Rescan] it is registered as a separate new slide, not as a new Rev or Conflict of the original. If it was an edit of the same slide, once it is registered connect it to the original with [Merge…].",
    '아직 등록되지 않은 새 내용입니다. [다시 스캔]하면 등록됩니다. 다시 스캔해도 그대로면 등록하다 실패한 것이니 현황 탭의 기록을 보세요.':
        'New content that is not registered yet. [Rescan] registers it. If it stays the same after rescanning, registration failed; check the log on the Status tab.',
    ' (이 장 {0}MB)':
        ' (this slide {0}MB)',
    '첫 장이 제목 슬라이드이거나 글자가 {0}자 미만이라 표지로 보았습니다.':
        'Treated as a cover because the first slide is a title slide or has fewer than {0} characters.',
    '제목이 목차 규칙에 맞습니다.':
        'The title matches the table-of-contents rule.',
    '구역 머리글 레이아웃이거나, 분류 규칙의 간지 제목이면서 글이 적어 간지로 보았습니다.':
        'Section header layout, or a section divider title in the category rules with little text, so treated as a section divider.',
    '글자가 10자 미만이고 그림이 없습니다.':
        'Fewer than 10 characters and no pictures.',
    '동영상 파일이 들어 있습니다{mb}. 크고 고쳐 쓰는 일이 거의 없어 등록하지 않습니다. 다른 덱에 넣을 때는 [열린 덱에 넣기 → 이 덱에 든 모습 그대로].':
        'Contains a video file{mb}. Not registered, since it is large and rarely edited. To put it in another deck, use [Insert into open deck → As it is in this deck].',
    '오디오 파일이 들어 있습니다{mb}. 다른 덱에 넣을 때는 [열린 덱에 넣기 → 이 덱에 든 모습 그대로].':
        'Contains an audio file{mb}. To put it in another deck, use [Insert into open deck → As it is in this deck].',
    '이 장이 설정한 크기보다 큽니다{mb}. 다른 덱에 넣을 때는 [열린 덱에 넣기 → 이 덱에 든 모습 그대로].':
        'This slide is larger than the set size{mb}. To put it in another deck, use [Insert into open deck → As it is in this deck].',
    '{why} {0}는 등록하지 않습니다. 기준은 [설정] → [분류·등록 규칙]에서 바꿉니다.':
        '{why} {0} will not be registered. Change the criteria in [Settings] → [Category and registration rules].',
    '  (숨긴 장)':
        '  (hidden slide)',
    '#{0}   라이브러리에 없음 · {1}{hidden}\n{2}':
        '#{0}   Not in library · {1}{hidden}\n{2}',
    '빠짐':
        'Missing',
    '#{0} · {1}\n라이브러리에 없음 · {2}{hidden}\n{3}\n\n더블클릭·스페이스 = 크게 보기 · 오른쪽 클릭 = 할 수 있는 일':
        '#{0} · {1}\nNot in library · {2}{hidden}\n{3}\n\nDouble-click / Space = Enlarge · Right-click = available actions',
    '그림: 이 덱 #{0} 에 든 모습':
        'Preview: as in this deck #{0}',
    '라이브러리에 없는 장 · {0}':
        'Slide not in the library · {0}',
    '\n{0}\n덱  {1}':
        '\n{0}\nDeck  {1}',
    '사용처 — 라이브러리에 등록되지 않은 장입니다':
        'Where used — this slide is not registered in the library',
    '크게 보기\tSpace':
        'Enlarge\tSpace',
    '덱 열기':
        'Open deck',
    '이 덱에서 빼기\tDel':
        'Remove from this deck\tDel',
    '다시 스캔 (새 내용 등록)':
        'Rescan (register new content)',
    '제외한 슬라이드… ({0} 되살리기)':
        'Removed slides… (Restore {0})',
    '등록 규칙 보기 (설정 → 분류·등록 규칙)…':
        'View registration rules (Settings → Category and registration rules)…',
    '그림 다시 만들기':
        'Rebuild previews',
    '⌕  ID · 제목 · 본문 · 파일 이름 · 키워드 · 메모 검색  (Ctrl+F)':
        '⌕  Search ID · title · text · file name · keywords · note  (Ctrl+F)',
    '≈ 뜻으로':
        '≈ By meaning',
    '켜 두면 검색어와 글자가 같지 않아도 뜻이 가까운 슬라이드를 함께 찾습니다 (전체 라이브러리에서, 가까운 순).\n표기가 다른 말(엑셀 ↔ Excel)이나 오타가 있어도 찾습니다. 글자가 그대로 맞는 것이 먼저 나옵니다.':
        'When on, also finds slides close in meaning even if the words differ from your search (across the whole library, closest first).\nFinds differently written terms (엑셀 ↔ Excel) and typos too. Exact text matches come first.',
    '기본 순서':
        'Default order',
    '최근 개정순':
        'Recently revised',
    '많이 쓰인 순':
        'Most used',
    '최근에 쓴 순':
        'Recently used',
    '제목순':
        'Title',
    '용량 큰 순':
        'Largest size',
    '목록을 놓는 순서.\n기본 순서 = 분류·ID 순 (파일 보기에서는 덱의 순서)\n최근 개정순 = 최신 Rev 의 내용이 처음 나온 날이 늦은 것부터\n많이 쓰인 순 = 들어 있는 덱이 많은 것부터\n최근에 쓴 순 = 그 슬라이드가 든 덱의 날짜가 늦은 것부터\n용량 큰 순 = 라이브러리에서 차지하는 용량(원본·이전 Rev·썸네일)이 큰 것부터. 칸마다 용량이 나온다':
        "Order of the list.\nDefault order = category, then ID (in file view, the order in the deck)\nRecently revised = newest Rev's content first appeared latest first\nMost used = in the most decks first\nRecently used = date of the decks containing the slide, latest first\nLargest size = space taken in the library (source, previous Revs, thumbnails), largest first. Each cell shows its size",
    '작게':
        'Small',
    '보통':
        'Medium',
    '크게':
        'Large',
    "썸네일의 크기. '목록'은 작은 그림 옆에 글을 놓아 한 화면에 더 많이 보여 줍니다.":
        "Thumbnail size. 'List' puts text beside a small preview to show more per screen.",
    '썸네일의 크기: 작게 · 보통 · 크게':
        'Thumbnail size: Small · Medium · Large',
    '목록':
        'List',
    '작은 그림 옆에 글을 놓아 한 화면에 더 많이 보여 줍니다.':
        'Puts text beside a small preview to show more per screen.',
    '▶ 열린 덱에 넣기':
        '▶ Insert into open deck',
    '고른 슬라이드를 지금 PowerPoint 에서 보고 있는 슬라이드 바로 뒤에 넣습니다.\n여러 장을 고르면 목록의 순서대로 들어갑니다. 그 덱의 서식(마스터)을 따르고, PowerPoint 에서 Ctrl+Z 로 취소할 수 있습니다.':
        "Inserts the selected slides right after the slide currently shown in PowerPoint.\nMultiple slides go in in list order. They follow that deck's template (master), and you can undo with Ctrl+Z in PowerPoint.",
    '◀ PPT 에서 찾기':
        '◀ Find in PPT',
    'PowerPoint 에서 고른 슬라이드가 라이브러리의 어느 슬라이드인지 찾아 목록에서 골라 줍니다.':
        'Finds which library slide the slide selected in PowerPoint is, and selects it in the list.',
    '썸네일':
        'Thumbnails',
    '모델 받기…':
        'Get model…',
    '임베딩 모델(약 {0:.0f}MB)을 이 PC 에 내려받습니다. 받고 나면 뜻이 가까운 것도 찾습니다.':
        'Downloads the embedding model (about {0:.0f}MB) to this PC. Once downloaded, it also finds slides close in meaning.',
    '✕ 닫기':
        '✕ Close',
    '누르면 크게 봅니다 (목록에서는 스페이스 키)':
        'Click to enlarge (Space in the list)',
    '아래 개정 이력의 줄을 누르면 그 Rev 의 그림을 봅니다':
        "Click a row in the revision history below to see that Rev's preview",
    '슬라이드를 선택하세요':
        'Select a slide',
    "고른 슬라이드를 즐겨찾기에 넣거나 뺍니다 (Ctrl+D). 왼쪽의 '★ 즐겨찾기'에서 모아 봅니다.\n주제별로 묶으려면 목록에서 오른쪽 클릭 → [모음에 넣기]를 쓰세요.":
        "Adds or removes the selected slides from Favorites (Ctrl+D). Browse them under '★ Favorites' on the left.\nTo group by topic, right-click in the list → [Add to collection].",
    '분류 ✎':
        'Category ✎',
    '고른 슬라이드의 분류를 바꿉니다.':
        'Changes the category of the selected slides.',
    '키워드·메모 ✎':
        'Keywords · note ✎',
    '역할 ✎':
        'Role ✎',
    '≈ 비슷한 것 보기':
        '≈ Show similar',
    '이 슬라이드와 내용이 비슷하거나, 덱에서 함께 쓰인 슬라이드를 전체 라이브러리에서 찾아 가까운 순으로 보여 줍니다.\n목록에서 오른쪽 클릭 → [비슷한 슬라이드 보기]로도 됩니다.':
        'Finds slides in the whole library that are similar in content to this slide or were used with it in decks, closest first.\nAlso available via right-click in the list → [View similar slides].',
    '덱 빌더에 추가':
        'Add to Deck Builder',
    '고른 슬라이드를 덱 빌더의 목록에 넣습니다 (목록에서 더블클릭해도 됩니다).':
        'Adds the selected slides to the Deck Builder list (double-clicking in the list also works).',
    '원본 열기':
        'Open source file',
    '라이브러리의 원본 파일(1장짜리 PPT)을 PowerPoint 로 엽니다.':
        'Opens the library source file (the single-slide PPT) in PowerPoint.',
    '최신과 비교…':
        'Compare with Latest…',
    '개정 이력에서 고른 Rev 와 최신 Rev 를 나란히 놓고 봅니다. 최신 Rev 를 골랐으면 바로 앞 Rev 와 견줍니다.':
        'Shows the Rev selected in the revision history side by side with the latest Rev. If the latest is selected, compares it with the Rev before it.',
    '계보…':
        'Lineage…',
    'Rev 를 차례로 늘어놓고, 각 Rev 가 지금 어느 덱에 들어 있는지 봅니다.':
        'Lists the Revs in order and shows which deck each Rev is currently in.',
    'Rev 를 새 ID 로 분리, 서식 수정을 새 Rev 로, Rev 순서 바꾸기':
        'Split Rev into a new ID, formatting edit as a new Rev, reorder Revs',
    '선택한 Rev 를 새 ID 로 분리':
        'Split selected Rev into a new ID',
    '서식 수정을 새 Rev 로…':
        'Formatting edit as new Rev…',
    '글꼴·색처럼 서식만 고치면 프로그램이 알아채지 못합니다. 그럴 때 직접 새 Rev 로 올립니다.\n라이브러리 원본을 고쳤으면 그대로, 덱에서 고쳤으면 사용처 표에서 그 덱을 고른 뒤 누르세요.':
        'The program cannot detect formatting-only edits such as font or color. Use this to save one as a new Rev yourself.\nIf you edited the library source file, press it as is; if you edited in a deck, select that deck in the where-used table first.',
    'Rev 순서 바꾸기…':
        'Reorder Revs…',
    'Rev 의 차례를 바꿉니다 (예: 중간에 잘못 끼워 넣은 것을 최신으로). 번호는 새 차례대로 다시 매기고, 덱의 태그는 고쳐 적습니다.\n개정 이력의 줄을 오른쪽 클릭 → [이 Rev 를 최신으로 올리기]가 더 빠릅니다.':
        'Changes the order of Revs (e.g. to make one wrongly inserted in the middle the latest). Numbers are reassigned in the new order and tags in decks are rewritten.\nRight-click a row in the revision history → [Make this Rev the latest] is quicker.',
    '개정 이력':
        'Revision history',
    '줄을 누르면 그 Rev 의 그림, 더블클릭하면 그 Rev 의 파일을 엽니다. 오른쪽 클릭 = 그 Rev 로 할 수 있는 일':
        "Click a row to see that Rev's preview, double-click to open that Rev's file. Right-click = what you can do with that Rev",
    '날짜':
        'Date',
    '출처':
        'Source',
    '메모':
        'Note',
    '사용처':
        'Where used',
    '상태':
        'State',
    '교체 대상 모두 선택':
        'Select all to replace',
    '주황으로 칠한 줄(교체 대상 폴더의 덱에 든 구버전)을 모두 고릅니다.':
        'Selects all rows painted orange (outdated slides in decks in update folders).',
    '바꾸기 전 비교…':
        'Compare before replacing…',
    '사용처 표에서 고른 덱에 든 것과 라이브러리 최신을 나란히 놓고 크게 봅니다.':
        "Shows the slide in the deck selected in the where-used table next to the library's Latest, enlarged.",
    '최신으로 교체':
        'Replace with Latest',
    '사용처 표에서 고른 덱의 이 슬라이드를 라이브러리 최신으로 바꿉니다. 바꾸기 전과 후를 먼저 보여 주고 확인을 받습니다.\nPowerPoint 에 열려 있는 덱은 닫지 않고 열린 문서에서 바꿉니다.':
        "Replaces this slide in the deck selected in the where-used table with the library's Latest. Shows before and after first and asks for confirmation.\nDecks open in PowerPoint are changed in the open document without closing them.",
    '누르면 나란히 놓고 크게 봅니다':
        'Click to view side by side, enlarged',
    '합치기…':
        'Merge…',
    '같은 장표인데 따로 등록된 슬라이드들을 한 슬라이드의 Rev 들로 합칩니다.\n목록에서 Ctrl·Shift 로 둘 이상 고른 뒤 누르세요.':
        'Merges slides that are the same slide but were registered separately into the Revs of one slide.\nSelect two or more in the list with Ctrl/Shift, then click.',
    '라이브러리에서 제외':
        'Remove from library',
    '고른 슬라이드를 라이브러리에서 뺍니다 (파일은 제외 보관으로 옮기고, 덱은 건드리지 않습니다).':
        'Removes the selected slides from the library (files are moved to the removed-slide archive; decks are not touched).',
    '라이브러리 관리':
        'Library management',
    ' ({n}장)':
        ' ({n} slides)',
    '덱 빌더에 {0}장 추가':
        'Added {0} slides to Deck Builder',
    '본문  ':
        'Body  ',
    '지금 · {0} #{1}\n{2}':
        'Now · {0} #{1}\n{2}',
    '교체 후\n{0}':
        'After replace\n{0}',
    '전체 슬라이드  {0}':
        'All slides  {0}',
    '여러 덱에서 쓰이는 것  {0}':
        'Used in several decks  {0}',
    '한 덱에서만 쓰이는 것  {0}':
        'Used in one deck only  {0}',
    '구버전이 쓰이고 있는 것  {0}':
        'Outdated in use  {0}',
    '최근 1달 안에 개정한 것  {0}':
        'Revised in the last month  {0}',
    '제목이 같은데 따로 등록된 것  {0}':
        'Same title, registered separately  {0}',
    '어느 덱에도 없는 것  {0}':
        'Not in any deck  {0}',
    '화면비가 16:9 가 아닌 것  {odd}':
        'Aspect ratio not 16:9  {odd}',
    '★ 즐겨찾기  {0}':
        '★ Favorites  {0}',
    '모음':
        'Collection',
    '키워드':
        'Keywords',
    '역할':
        'Role',
    '덱의 이야기에서 그 장이 맡는 자리입니다. 오른쪽 칸의 [역할 ✎]이나 오른쪽 클릭으로 정합니다.\n(제안 N) = 아직 정하지 않았지만 제목의 낱말이나 가까운 슬라이드를 보고 프로그램이 짐작한 것':
        "The part this slide plays in the deck's story. Set it with [Role ✎] in the right panel or by right-clicking.\n(Suggested N) = not set yet, but guessed by the app from words in the title or nearby slides",
    '정하지 않음':
        'Not set',
    ' (제안 {maybe})':
        ' (suggested {maybe})',
    '형태':
        'Type',
    '슬라이드가 무엇으로 이루어졌는지 파일에서 읽어 자동으로 나눈 것입니다 (표가 있으면 표, 차트가 있으면 차트, 글이 적고 그림이 있으면 그림·화면)':
        'Sorted automatically by reading what the slide contains from the file (table if it has a table, chart if it has a chart, picture or screen if it has little text and an image)',
    '분류':
        'Category',
    '폴더 · 파일':
        'Folder · file',
    '✎ = 교체 대상 폴더(덱을 고쳐도 되는 곳). 폴더를 오른쪽 클릭해 넣고 뺍니다\n☁ = OneDrive 에만 있어 아직 못 읽은 PPT. 오른쪽 클릭으로 이 PC 에 받으면 읽습니다':
        '✎ = update folder (where decks may be edited). Right-click a folder to add or remove it\n☁ = PPT only on OneDrive, not read yet. Right-click to download it to this PC and read it',
    '  (받는 중)':
        '  (downloading)',
    '{path}\nOneDrive 에만 있어 아직 못 읽은 PPT ({0})\n더블클릭·오른쪽 클릭 = 이 PC 로 받아서 읽기':
        '{path}\nPPT only on OneDrive, not read yet ({0})\nDouble-click / right-click = Download to this PC and read',
    '\n✎ 교체 대상: 태그를 적고 구버전 슬라이드를 바꿀 수 있는 곳':
        '\n✎ Updatable: where tags can be written and outdated slides replaced',
    " (상위 폴더 '{0}' 에서 정함)":
        " (set by parent folder '{0}')",
    '{0}\n더블클릭 = 파일 열기{where}':
        '{0}\nDouble-click = open file{where}',
    '\n오른쪽 클릭 = 교체 대상에 넣기·빼기':
        '\nRight-click = add to / remove from update folders',
    '\n읽기만 하는 폴더':
        '\nRead-only folder',
    '\n☁ OneDrive 에만 있어 아직 못 읽은 PPT {0}개 — 오른쪽 클릭으로 이 PC 에 받으면 읽습니다':
        '\n☁ {0} PPT files only in OneDrive, not read yet — right-click to download to this PC and read them',
    '{first}   제안?\n{rest}':
        '{first}   suggestion?\n{rest}',
    '글자 일치':
        'Text match',
    '\n같은 장표인데 따로 등록된 것 (글이 거의 같아 숨김): ':
        '\nSame slide registered separately (hidden because the text is nearly identical): ',
    "\n왼쪽의 '제목이 같은데 따로 등록된 것'에서 모아 보고 합칠 수 있습니다":
        "\nUse 'Same title, registered separately' on the left to collect and merge them",
    '{0}개 · 더블클릭하면 덱 빌더에 추가됩니다 · 스페이스 = 크게 보기 · 주황색 = 구버전이 어딘가에서 쓰이는 중 · 칸 오른쪽 위 = Rev 의 수':
        '{0} slides · Double-click to add to Deck Builder · Space = enlarge · Orange = an outdated Rev is in use somewhere · Top right of a cell = number of Revs',
    '덱의 순서대로':
        'In deck order',
    '라이브러리에 없는 장은 맨 뒤':
        'Slides not in the library go last',
    ' · 이 파일 {0}장 중 {1}장이 라이브러리에 있음':
        ' · {1} of the {0} slides in this file are in the library',
    '{0}장 · ':
        '{0} slides · ',
    ' · 없는 {0}장은 회색 칸 (':
        ' · {0} missing slides are gray cells (',
    ' · 모두 최신':
        ' · All latest',
    ' · 최신이 아닌 것 {old}장(주황색)':
        ' · {old} not latest (orange)',
    '\n복제 후 수정? {copied}장: 복제해서 다른 내용으로 고친 장이면 오른쪽 클릭 → [새 ID 로 만들기]':
        '\nEdited copy? {copied} slides: if a slide was duplicated and edited into different content, right-click → [Create as new ID]',
    "{0}개 · 역할 '{1}'":
        "{0} · role '{1}'",
    " · 그중 {maybe}개는 제안 (칸에 '제안?') — 맞는 것을 골라(Ctrl+A = 모두) 오른쪽 클릭 → 역할 → [제안대로 확정], 틀린 것은 다른 역할로 바꾸거나 [역할 없음]":
        " · {maybe} of them are suggestions ('suggestion?' in the cell) — select the correct ones (Ctrl+A = all), right-click → role → [Confirm as suggested], and change wrong ones to another role or [No role]",
    ' · 골라서 오른쪽 클릭 → 역할 로 정합니다':
        ' · Select, right-click → Role to set it',
    "{0}개 · 형태 '{1}' (파일에서 자동으로 읽은 것) · 더블클릭하면 덱 빌더에 추가됩니다":
        "{0} · type '{1}' (read automatically from the file) · double-click to add to Deck Builder",
    '{0}개 · 가까운 순 (첫 칸이 기준 슬라이드) · 내용 % = 글이 비슷한 정도 · 같은 덱 = 함께 든 덱 수 · 바로 뒤 = 기준 슬라이드의 다음 장으로 쓰인 횟수':
        '{0} slides · nearest first (first cell is the reference slide) · content % = how similar the text is · same deck = number of decks containing both · next = times used as the slide after the reference slide',
    ' · 같은 장표 +N = 따로 등록됐지만 글이 거의 같아 가장 최근 것만 보인 것 (모두 {hidden}개 숨김, 칸에 마우스를 올리면 ID)':
        ' · same slide +N = registered separately but the text is nearly identical, so only the most recent is shown ({hidden} hidden in all; hover over a cell for the ID)',
    '{0}개 · 글자가 그대로 맞는 것 먼저, 그다음 뜻이 가까운 순 (뜻 % = 검색어와 가까운 정도) · 전체 라이브러리에서':
        '{0} slides · exact text matches first, then closest in meaning (meaning % = closeness to the search) · across the whole library',
    ' · 담은 순서대로 · 오른쪽 클릭으로 넣고 뺍니다 · 더블클릭하면 덱 빌더에 추가됩니다 · 스페이스 = 크게 보기':
        ' · in the order added · right-click to add or remove · double-click to add to Deck Builder · Space = Enlarge',
    '즐겨찾기':
        'Favorites',
    '{0}개 · ':
        '{0} slides · ',
    "모음 '{0}'":
        "Collection '{0}'",
    '{0}개 · 크기가 16:9 가 아닌 슬라이드입니다 (제목 줄 끝에 4:3, A4 등으로 표시) · 16:9 덱에 넣으면 PowerPoint 가 크기를 맞추면서 배치가 조금 달라질 수 있습니다':
        '{0} slides · slides not 16:9 (shown as 4:3, A4, etc. at the end of the title line) · inserting into a 16:9 deck lets PowerPoint adjust the size, so the layout may shift slightly',
    '{0}개 · 제목이 같은 것끼리 나란히 놓았습니다 (날짜순) · 같은 장표의 옛 버전·새 버전이면 Ctrl 로 함께 골라 오른쪽의 [합치기…]를 누르세요':
        '{0} slides · titles that match are placed side by side (by date) · for old and new versions of the same slide, select both with Ctrl and click [Merge…] on the right',
    '{0}개 · 이 폴더(하위 폴더 포함)의 덱 {1}개에 쓰인 슬라이드 · 번호 옆 = 이 폴더에 든 것의 상태 · 오른쪽 = 그 Rev 를 쓰는 곳의 수':
        '{0} slides · slides used in {1} decks in this folder (including subfolders) · beside the number = status of what is in this folder · right = number of places using that Rev',
    '\n☁ OneDrive 에만 있어 아직 못 읽은 PPT {0}개 ({1}) · 폴더를 오른쪽 클릭 → [이 PC 로 받기]. 다 받으면 자동으로 읽어 여기에 나옵니다':
        '\n☁ {0} PPT files only in OneDrive, not read yet ({1}) · right-click the folder → [Download to this PC]. Once downloaded they are read automatically and appear here',
    '☁ {0} ({1}) · OneDrive 에만 있어 이 PC 에 내용이 없으므로 아직 읽지 않았습니다':
        '☁ {0} ({1}) · only in OneDrive, so there is no content on this PC; not read yet',
    ' · 지금 받는 중입니다. 다 받으면 자동으로 읽습니다':
        ' · downloading now. It will be read automatically when finished',
    '\n더블클릭하거나 오른쪽 클릭 → [이 PC 로 받아서 읽기]. 다 받으면 자동으로 읽어 덱으로 나옵니다':
        '\nDouble-click or right-click → [Download to this PC and read]. Once downloaded, it is read automatically and appears as a deck',
    '\n용량 큰 순 · 보이는 {0}개 합계 {1} · 골라서 Del = 라이브러리에서 제외 (용량은 [제외한 슬라이드…]에서 완전히 삭제해야 줄어듭니다)':
        '\nLargest first · {0} shown, total {1} · Select and press Del = Remove from library (the size shrinks only after you delete permanently in [Removed slides…])',
    '\n검색어가 들어간 파일:  ':
        '\nFiles containing the search term:  ',
    '{0} — {1}장 중 {2}장이 라이브러리에 있음':
        '{0} — {2} of {1} slides are in the library',
    ' (표지·간지 등 {0}장은 등록하지 않음)':
        ' ({0} slides such as covers and section dividers not registered)',
    '  외 {0}개':
        '  and {0} more',
    '{name} · {0}개 · 더블클릭 = 열린 덱에 넣기 · 스페이스 = 크게 보기':
        '{name} · {0} slides · Double-click = Insert into open deck · Space = Enlarge',
    '비슷한 슬라이드 찾기 준비 중 {done}/{total}':
        'Preparing similar-slide search {done}/{total}',
    '기준':
        'Reference',
    ' · 같은 장표 +{0}':
        ' · same slide +{0}',
    '뜻 {0}%':
        'Meaning {0}%',
    '≈ {0} 와 비슷하거나 함께 쓰인 슬라이드':
        '≈ Slides similar to or used together with {0}',
    '≈ 뜻으로 찾기: {0}':
        '≈ Find by meaning: {0}',
    '  ·  준비하는 중…':
        '  ·  Preparing…',
    '  ·  onnxruntime·tokenizers 가 설치되지 않아 글자가 비슷한 것과 함께 쓰인 기록만으로 찾습니다':
        '  ·  onnxruntime·tokenizers is not installed, so search relies only on similar text and co-usage records',
    '  ·  임베딩 모델이 없어 글자가 비슷한 것과 함께 쓰인 기록만으로 찾습니다':
        '  ·  No embedding model, so search uses only similar text and co-use records',
    '  ·  벡터를 만드는 중 (남은 {0}장은 글자가 비슷한 정도만 봅니다)':
        '  ·  Building vectors ({0} remaining slides are compared by text similarity only)',
    '임베딩 모델 받기':
        'Download embedding model',
    '뜻이 가까운 슬라이드를 찾는 데 쓰는 모델을 내려받습니다.\n\n모델  multilingual-e5-small (MIT 라이선스), 약 {0:.0f}MB\n받는 곳  huggingface.co/intfloat/multilingual-e5-small\n저장할 곳  {folder}\n\n모델은 이 PC 안에서만 돌며, 슬라이드의 내용은 밖으로 보내지 않습니다.\n받을까요?':
        'Downloads the model used to find slides close in meaning.\n\nModel  multilingual-e5-small (MIT license), about {0:.0f}MB\nSource  huggingface.co/intfloat/multilingual-e5-small\nSave to  {folder}\n\nThe model runs only on this PC, and slide contents are not sent out.\nDownload it?',
    '받지 못했습니다.\n{error}':
        'Could not download.\n{error}',
    '모델 받는 중 {0:.0f}/{1:.0f}MB':
        'Downloading model {0:.0f}/{1:.0f}MB',
    '파일을 찾을 수 없습니다.\n{path}':
        'File not found.\n{path}',
    '이 덱의 라이브러리 슬라이드 {n}장에는 아직 태그가 없습니다.\n\n교체 대상 폴더의 덱이라 다음 [다시 스캔] 때 태그를 적습니다. 그 전에 이 덱에서 그 슬라이드를 고치면 라이브러리와의 연결이 끊겨 새 슬라이드로 등록될 수 있습니다.':
        '{n} library slides in this deck have no tag yet.\n\nThis deck is in an update folder, so tags are written at the next [Rescan]. If you edit those slides in this deck before then, the link to the library is lost and they may be registered as new slides.',
    '이 덱의 라이브러리 슬라이드 {n}장에는 태그가 없습니다 (교체 대상 폴더 밖의 덱).\n\n보기만 할 때는 상관없습니다. 이 덱에서 그 슬라이드를 고치면 라이브러리와의 연결이 끊겨 새 슬라이드로 등록될 수 있습니다.\n\n고칠 덱이면 왼쪽 트리에서 이 덱의 폴더를 오른쪽 클릭해 교체 대상으로 정하고 [다시 스캔]하세요. 태그를 적습니다.':
        '{n} library slides in this deck have no tag (deck outside the update folders).\n\nIf you only view it, this does not matter. If you edit those slides in this deck, the link to the library is lost and they may be registered as new slides.\n\nIf you will edit this deck, right-click its folder in the left tree, set it as an update folder, and [Rescan]. Tags will be written.',
    '태그 없는 덱':
        'Decks without tags',
    '다시 알리지 않기':
        "Don't show again",
    '그림 없음':
        'No preview',
    '그림을 만들지 못했습니다':
        'Could not create preview',
    '그림: 이 덱 #{index} 에 든 모습 — ':
        'Preview: as it is in this deck #{index} — ',
    '최신 r{rev}':
        'Latest r{rev}',
    '구버전 r{rev} (라이브러리 최신은 r{0})':
        'Outdated r{rev} (latest in library is r{0})',
    'r{rev} 을 이 덱에서 고친 것 [{0}]':
        'r{rev} edited in this deck [{0}]',
    '그림: 라이브러리 최신 Rev {0}':
        'Preview: library latest Rev {0}',
    '  ·  크기 {0} ({1})':
        '  ·  Size {0} ({1})',
    '{0}  ·  Rev {1}  ·  최종 개정 {2}{shape}  ·  라이브러리 용량 {3}':
        '{0}  ·  Rev {1}  ·  Last revised {2}{shape}  ·  Library size {3}',
    '\n⚠ 확대/축소(Zoom) 포함: 다른 슬라이드를 가리키므로, 그 슬라이드가 없는 덱에 넣으면 끊깁니다. {0}':
        '\n⚠ Contains Zoom: it points to another slide, so it breaks in a deck without that slide. {0}',
    '원본 파일  slides\\{sid}.pptx':
        'Source file  slides\\{sid}.pptx',
    '역할 {0}{1} ✎':
        'Role {0}{1} ✎',
    '제안입니다 ({0}을 보고 짐작). 맞으면 눌러서 [제안대로 확정]하세요.\n':
        'This is a suggestion (guessed from {0}). If correct, click [Confirm as suggested].\n',
    '제목의 낱말':
        'title words',
    '가까운 슬라이드에 정해 둔 역할':
        'roles set on nearby slides',
    "덱의 이야기에서 이 장이 맡는 자리: 현황 → 문제점 → 대안 → 계획 → 효과 → 결론, 그리고 참고.\n정해 두면 왼쪽 트리의 '역할'에서 모아 볼 수 있고, 내용이 가까운 다른 슬라이드에도 같은 역할을 제안합니다.":
        "The place this slide holds in the deck's story: background → problem → solution → plan → benefits → conclusion, plus appendix.\nOnce set, you can browse them under 'Role' in the left tree, and the same role is suggested for other slides with similar content.",
    '\n형태: {0} (파일에서 자동으로 읽음)':
        '\nType: {0} (read automatically from the file)',
    '★ 즐겨찾기':
        '★ Favorites',
    '분류 {0} ✎':
        'Category {0} ✎',
    '키워드  {words}\n':
        'Keywords  {words}\n',
    '메모  {memo}\n':
        'Note  {memo}\n',
    '누르면 키워드와 메모를 붙이거나 고칩니다 (F2). 검색에 걸리고, 키워드는 왼쪽 트리에도 나옵니다.':
        'Click to add or edit keywords and a note (F2). They are searchable, and keywords also appear in the left tree.',
    '\n이 Rev 를 등록할 때의 덱 이름입니다. 지금은 이 파일이 없습니다 (이름이 바뀌었거나 옮겨짐·지워짐). 프로그램은 파일 이름을 바꾸지 않습니다':
        '\nThe deck name when this Rev was registered. This file no longer exists (renamed, moved or deleted). The program never renames files',
    '\n이 Rev 를 등록할 때의 덱':
        '\nThe deck when this Rev was registered',
    '  (지금은 없는 파일)':
        '  (file no longer exists)',
    '이 덱에 든 Rev':
        'Rev in this deck',
    '이 덱에서는 이 Rev 를 고쳐 쓰고 있음 ({0})':
        'This deck uses an edited version of this Rev ({0})',
    '대상':
        'Updatable',
    '읽기 전용':
        'Read-only',
    '\n교체 대상: 교체 대상 폴더의 덱에 구버전이 들어 있습니다':
        '\nUpdatable: a deck in an update folder contains an outdated slide',
    '▶ 열림 · ':
        '▶ Open · ',
    '\n지금 PowerPoint 에 열려 있는 덱입니다. 닫지 않고 교체할 수 있습니다 (열린 문서에서 바꾸고, 되돌리기는 PowerPoint 의 Ctrl+Z)':
        '\nThis deck is open in PowerPoint right now. You can replace without closing it (changes are made in the open document; undo with Ctrl+Z in PowerPoint)',
    '복제 후 수정?':
        'Edited copy?',
    '같은 덱에 이 ID 의 원래 내용이 그대로 있는데 이 장은 내용이 다릅니다. PowerPoint 에서 복제하면 태그(ID)도 함께 복제됩니다.\n복제해서 다른 내용으로 고친 장이면 오른쪽 클릭 → [새 ID 로 만들기], 같은 장표를 고친 것이면 [새 Rev 로 올리기]':
        "This ID's original content is still in the same deck, but this slide's content differs. Duplicating in PowerPoint duplicates the tag (ID) too.\nIf you duplicated it and edited it into different content, right-click → [Create as new ID]; if you edited the same slide, [Save as new Rev]",
    '사용처 ':
        'Where used: ',
    '건   교체 대상 {0}   ·   ':
        ', to replace: {0}   ·   ',
    '   ·  최신 r{0} 이 그대로 든 덱은 지금 없음':
        '   ·  No deck currently holds latest r{0} unchanged',
    "덱을 골라(Ctrl·Shift 로 여러 개) 아래 버튼으로 교체합니다. 더블클릭 = 덱 열기, 오른쪽 클릭 = 그 덱으로 할 수 있는 일.\n주황 줄 = 교체 대상 (교체 대상 폴더의 덱에 든 구버전). 폴더가 '제외'인 덱의 구버전은 칠하지 않지만 직접 골라 교체할 수 있습니다.\n굵은 글씨 ▶ 열림 = 지금 PowerPoint 에 열려 있는 덱":
        'Select decks (several with Ctrl/Shift) and replace with the buttons below. Double-click = open deck, right-click = what you can do with that deck.\nOrange row = to replace (outdated slide in a deck in an update folder). Outdated slides in decks in read-only folders are not painted but can be selected and replaced manually.\nBold ▶ Open = deck currently open in PowerPoint',
    '그림을 만드는 중…':
        'Creating preview…',
    '이 Rev 의 그림이 없습니다':
        'No preview for this Rev',
    '  (라이브러리 최신)':
        '  (library latest)',
    '그림: Rev {rev}':
        'Preview: Rev {rev}',
    '  ·  목록의 칸을 다시 누르면 원래대로':
        '  ·  Click the cell in the list again to restore',
    'r{rev} 의 그림 보기':
        'View preview of r{rev}',
    'r{rev} 의 파일 열기':
        'Open file of r{rev}',
    '이 Rev(r{rev}) 를 최신으로 올리기':
        'Make this Rev (r{rev}) the latest',
    "중간 Rev 로 잘못 끼워 넣었을 때. 이 Rev 가 맨 뒤(최신)로 가고 번호를 다시 매깁니다. 지금 최신이 든 덱은 '구버전'이 됩니다.":
        "For a Rev wrongly inserted in the middle. This Rev moves to the end (Latest) and numbers are reassigned. The deck that has the current Latest becomes 'Outdated'.",
    'r{rev} 를 새 ID 로 분리':
        'Split r{rev} to new ID',
    'r{rev} 만 라이브러리에서 제외':
        'Remove only r{rev} from library',
    'Rev 순서 바꾸기':
        'Reorder Revs',
    '스캔·교체가 끝난 뒤에 해 주세요.':
        'Do this after the scan or replace finishes.',
    'Rev 가 하나뿐입니다.':
        'There is only one Rev.',
    '순서가 그대로입니다.':
        'The order is unchanged.',
    '\n번호 다시 매김: {moved}\n최신: r{cur} → r{0} (새 번호 r{1})\n\n':
        '\nRenumbered: {moved}\nLatest: r{cur} → r{0} (new number r{1})\n\n',
    '{sid} 의 Rev 차례를 바꿉니다.\n새 순서(오래된 것부터): ':
        'Change the Rev order of {sid}.\nNew order (oldest first): ',
    "지금 최신(r{cur})이 든 덱 {users}곳은 그 뒤 '구버전'으로 보입니다.\n":
        "The {users} decks containing the current latest (r{cur}) will then show as 'Outdated'.\n",
    '덱에 적힌 옛 번호 태그는 내용으로 알아보고 교체 대상 덱은 바로 고쳐 적습니다 (덱은 먼저 백업).\n바꾸기 직전의 대장은 _index\\slidelib.before_reorder.db 에 남습니다. 계속할까요?':
        'Old-numbered tags written in decks are recognized by content, and updatable decks are rewritten right away (decks are backed up first).\nThe index just before the change is kept in _index\\slidelib.before_reorder.db. Continue?',
    'Rev 순서 바꾸는 중… PowerPoint 를 구동합니다':
        'Reordering Revs… starting PowerPoint',
    '{sid}: 새 순서 ':
        '{sid}: new order ',
    ' (예전 {0})':
        ' ({0} before)',
    '이 Rev 의 파일이 보관되어 있지 않습니다.':
        'The file for this Rev is not archived.',
    '교체 대상이 없습니다':
        'Nothing to replace',
    ' — 구버전 {other}줄은 교체 대상 폴더 밖의 덱입니다 (직접 골라 교체할 수는 있습니다)':
        ' — {other} outdated rows are in decks outside the update folders (you can still pick and replace them manually)',
    '최신 슬라이드로 교체':
        'Replace with latest slide',
    'Rev {rev} 로 교체':
        'Replace with Rev {rev}',
    '사용처 표에서 구버전(또는 덱에서 고침)인 덱을 먼저 골라 주세요.':
        'First pick a deck that is Outdated (or Edited in deck) in the where-used table.',
    '\n\n교체할까요? 덱은 먼저 백업하고, 숨김·발표자 노트는 그대로 둡니다. (현황 탭의 [교체 되돌리기…]로 되돌릴 수 있습니다. 열려 있는 덱은 PowerPoint 의 Ctrl+Z)':
        '\n\nReplace it? The deck is backed up first, and hidden slides and speaker notes are kept. (You can undo it with [Undo replace…] on the Status tab. For a deck that is open, use Ctrl+Z in PowerPoint)',
    "\n※ 최신이 아닌 r{rev} 을 넣으므로, 바꾼 뒤 이 장은 '구버전 r{rev}→최신'으로 보입니다. 뜻하고 넣은 것이니 그대로 두면 됩니다.":
        "\n※ Because r{rev}, which is not the latest, is inserted, this slide will appear as 'Outdated r{rev}→latest' after replacing. It was put in on purpose, so just leave it.",
    '교체':
        'Replace',
    '교체 중… PowerPoint 를 구동합니다':
        'Replacing… starting PowerPoint',
    '\n라이브러리 ':
        '\nLibrary: ',
    '교체 ':
        'Replaced ',
    '이 덱에서 빼기':
        'Remove from this deck',
    '\n\n덱 파일에서 이 {0}장을 지웁니다. 라이브러리의 슬라이드와 다른 덱은 그대로입니다.\n덱은 먼저 백업합니다 (현황 탭의 [교체 되돌리기…]로 되돌릴 수 있습니다. 열려 있는 덱은 PowerPoint 의 Ctrl+Z). 지울까요?':
        '\n\nDeletes these {0} slides from the deck file. Library slides and other decks are not affected.\nThe deck is backed up first (undo with [Undo replace…] on the Status tab; for open decks, Ctrl+Z in PowerPoint). Delete?',
    '덱에서 빼는 중… PowerPoint 를 구동합니다':
        'Removing from deck… starting PowerPoint',
    '지웠습니다':
        'deleted',
    '{sid} 에는 Rev 가 {0}개 있습니다. 무엇을 뺄까요?':
        '{sid} has {0} Revs. What do you want to remove?',
    '■ r{rev} 만 제외{0}\n이 Rev 만 빼고 나머지 Rev 와 이력은 남깁니다.':
        '■ Remove only r{rev}{0}\nRemoves only this Rev and keeps the other Revs and history.',
    ' (최신 Rev)':
        ' (latest Rev)',
    ' (개정 이력에서 고른 Rev)':
        ' (Rev picked in revision history)',
    ' r{0} 이 다시 최신이 됩니다.':
        ' r{0} becomes the latest again.',
    ' 이 Rev 가 그대로 든 덱은 지금 없습니다.':
        ' No deck currently contains this Rev as is.',
    " 이 Rev 가 그대로 든 덱 {same}곳의 그 장은 '제외함'으로 보입니다.":
        " The slide in {same} decks that hold this Rev unchanged will show as 'Removed'.",
    '\n\n■ ID 전체 제외\nRev {0}개와 이력을 모두 뺍니다. 이 ID 를 쓰는 덱 {used}곳의 그 장은 더 이상 추적하지 않습니다.\n\n어느 쪽이든 덱 파일은 건드리지 않고, 뺀 것은 [제외한 슬라이드…]에서 되살릴 수 있습니다.\n다른 Rev 를 빼려면 [취소]하고 오른쪽 개정 이력 표에서 그 Rev 의 줄을 누른 뒤 다시 하세요 (그 줄의 오른쪽 클릭 메뉴에도 있습니다).':
        "\n\n■ Remove whole ID\nRemoves all {0} Revs and the history. That slide is no longer tracked in the {used} decks that use this ID.\n\nEither way, deck files are not touched, and removed items can be restored in [Removed slides…].\nTo remove a different Rev, click [Cancel], select that Rev's row in the revision history table on the right, then try again (it is also in that row's right-click menu).",
    'r{rev} 만 제외':
        'Remove only r{rev}',
    'ID 전체 제외 (Rev {0}개)':
        'Remove whole ID ({0} Revs)',
    'Rev 만 제외':
        'Remove Rev only',
    '{sid} 의 r{rev} 만 라이브러리에서 뺍니다. 나머지 Rev 와 이력은 남습니다.\n':
        'Only r{rev} of {sid} is removed from the library. Other Revs and history remain.\n',
    '이 Rev 가 최신이므로 그 앞 Rev 가 다시 최신이 됩니다.\n':
        'This Rev is the latest, so the Rev before it becomes Latest again.\n',
    '덱 파일은 건드리지 않고, 뺀 것은 [제외한 슬라이드…]에서 되살릴 수 있습니다.\n\n계속할까요?':
        'Deck files are not touched, and removed items can be restored in [Removed slides…].\n\nContinue?',
    'Rev 를 빼는 중… PowerPoint 를 구동합니다':
        'Removing Rev… starting PowerPoint',
    '{sid} 의 r{rev} 만 뺐습니다. [제외한 슬라이드…]에 {new} 로 보관했습니다':
        'Removed only r{rev} of {sid}. Kept in [Removed slides…] as {new}',
    '{0}장({size})을 ID 전체(그 슬라이드의 모든 Rev)로 라이브러리에서 뺍니다.\n\n{1}\n\n파일은 지우지 않고 _removed 폴더에 보관합니다. 덱에 들어 있는 슬라이드는 그대로 남고, 더 이상 추적하지 않습니다.\n용량을 비우려면 뺀 뒤 [제외한 슬라이드…]에서 완전히 삭제하세요. 계속할까요?':
        'Removes {0} slides ({size}) from the library by whole ID (all Revs of each slide).\n\n{1}\n\nFiles are not erased but kept in the _removed folder. Slides inside decks stay as they are and are no longer tracked.\nTo free space, delete them permanently in [Removed slides…] after removing. Continue?',
    '되살림: {0}':
        'Restored: {0}',
    'PowerPoint 에서 덱을 열고, 넣을 자리 바로 앞의 슬라이드를 골라 두세요':
        'Open the deck in PowerPoint and select the slide just before where to insert',
    '{0}번 슬라이드 뒤':
        'After slide {0}',
    '넣을 곳:  ':
        'Insert into:  ',
    '⚠ 태그 없는 덱 (라이브러리 슬라이드 {n}장): 여기서 고치면 라이브러리와의 연결이 끊길 수 있습니다':
        '⚠ Deck without tags ({n} library slides): editing here may break the link to the library',
    ' · 다음 스캔 때 태그를 적습니다':
        ' · Tags are written at the next scan',
    ' · 고칠 덱이면 왼쪽 트리에서 폴더를 교체 대상으로 정하세요':
        ' · If you will edit this deck, set its folder as an update folder in the left tree',
    '열린 덱에 넣기':
        'Insert into open deck',
    '넣을 장을 목록에서 먼저 골라 주세요.':
        'Select the slides to insert from the list first.',
    '{0}장을 PowerPoint 에서 보고 있는 장 뒤에 넣습니다. 어느 모습으로 넣을까요?\n\n  · 이 덱에 든 모습 그대로: 원본 덱의 장을 그대로 복사합니다 (숨김·발표자 노트·태그 포함).':
        'Insert {0} slides after the slide you are viewing in PowerPoint. Which version to insert?\n\n  · As it is in this deck: copies the slides from the source deck as they are (including hidden state, speaker notes and tags).',
    '\n  · 라이브러리 최신으로: 라이브러리의 최신 Rev 파일을 넣습니다.':
        "\n  · Latest from library: inserts the library's latest Rev file.",
    ' 라이브러리에 없는 {pages}장도 같이 넣습니다.':
        ' {pages} slides not in the library are also inserted.',
    ' 라이브러리에 없는 {pages}장은 뺍니다.':
        ' {pages} slides not in the library are left out.',
    "\n\n※ 구버전 {old}장: 그대로 넣으면 받는 덱에서도 '구버전'으로 보입니다.":
        "\n\n※ {old} Outdated slides: if inserted as is, they also show as 'Outdated' in the receiving deck.",
    "\n※ 충돌·덱에서 고친 {edited}장: 그대로 넣으면 받는 덱에서도 '충돌'로 보입니다. 먼저 처리하거나 라이브러리 최신으로 넣는 것을 권합니다.":
        "\n※ {edited} Conflict / edited-in-deck slides: if inserted as is, they also show as 'Conflict' in the receiving deck. Handle them first or insert the library's latest.",
    '\n\n원본 덱은 저장된 파일에서 복사합니다 (PowerPoint 에서 고치는 중인 내용은 들어가지 않습니다).':
        '\n\nThe source deck is copied from the saved file (content being edited in PowerPoint is not included).',
    '이 덱에 든 모습 그대로':
        'As it is in this deck',
    '라이브러리 최신으로':
        'Latest from library',
    '넣을 슬라이드를 목록에서 먼저 골라 주세요.':
        'First pick the slides to insert in the list.',
    '다른 작업이 끝난 뒤에 다시 해 주세요.':
        'Try again after the other task finishes.',
    '{0}장을 한꺼번에 넣습니다. 계속할까요?':
        'Insert {0} slides at once. Continue?',
    '넣는 중…  {names}':
        'Inserting…  {names}',
    '✔ {0}번 뒤에 {1}장 넣음 ({names})':
        '✔ Inserted {1} slides after {0} ({names})',
    ' · 크기가 다른 {0}장은 덱에 맞춰짐':
        ' · {0} slides of a different size are fitted to the deck',
    ' · 취소는 PowerPoint 에서 Ctrl+Z':
        ' · To undo, press Ctrl+Z in PowerPoint',
    '이 덱은 마지막 스캔 뒤에 바뀌어 장 번호가 어긋날 수 있습니다. 그래도 지금 파일의 그 번호 장을 넣을까요?\n([다시 스캔] 뒤에 하면 정확합니다)':
        'This deck changed since the last scan, so slide numbers may be off. Insert the slide with that number in the current file anyway?\n(It is accurate after [Rescan])',
    '넣는 중…  {0} 의 {names}':
        'Inserting…  {names} from {0}',
    '✔ {0}번 뒤에 {1}장 넣음 ({2} 의 {names}, 덱에 든 모습 그대로)':
        '✔ Inserted {1} slides after {0} ({names} from {2}, as it is in the deck)',
    ' · 크기가 달라 덱에 맞춰짐':
        ' · resized to fit the deck because the size differs',
    '다음 슬라이드에는 같은 덱의 다른 슬라이드로 가는 확대/축소(Zoom)가 있습니다:\n   {0}':
        'The following slides have a Zoom to another slide in the same deck:\n   {0}',
    ' 외 {0}장':
        ' and {0} more slides',
    '\n\nZoom 이 가리키는 슬라이드가 없는 덱에 넣으면, PowerPoint 가 Zoom 링크와 그 미리보기 그림을 끊어 그 자리가 깨진 채로 남습니다.\n':
        '\n\nIf you insert into a deck that does not contain the slide a Zoom points to, PowerPoint breaks the Zoom link and its preview image, leaving that spot broken.\n',
    '{0}.\n\n그래도 넣을까요?':
        '{0}.\n\nInsert anyway?',
    'PowerPoint 에서 찾기':
        'Find in PowerPoint',
    ' (태그가 없어 지난 스캔 기록으로 찾음)':
        ' (found from the last scan record, as there is no tag)',
    '(이 덱은 r{rev}, 최신은 r{cur})':
        '(this deck has r{rev}, latest is r{cur})',
    '(Rev {cur}, 최신)':
        '(Rev {cur}, latest)',
    '#{0}: {1} — 라이브러리에서 제외한 슬라이드입니다':
        '#{0}: {1} — slide removed from the library',
    '#{0}: 라이브러리에 없습니다':
        '#{0}: not in the library',
    '찾기:  ':
        'Find:  ',
    '\n\n표지·목차·간지는 등록하지 않습니다.\n새로 만들었거나 고친 슬라이드라면 덱을 저장한 뒤 [다시 스캔]하면 등록됩니다.':
        '\n\nCovers, tables of contents and section dividers are not registered.\nIf the slide is new or edited, save the deck and then [Rescan] to register it.',
    '라이브러리':
        'Library',
    ' (최신)':
        ' (Latest)',
    '#{0} · {1} · 라이브러리에 없음 ({2})':
        '#{0} · {1} · Not in library ({2})',
    '이 덱에 든 것':
        'In this deck',
    '이 덱에 든 것 · Rev {rev} 을 덱에서 고친 모습':
        'In this deck · Rev {rev} as edited in the deck',
    '넣을 것':
        'To insert',
    '비교':
        'Compare',
    'Rev 가 하나뿐이라 견줄 것이 없습니다.':
        'There is only one Rev, so there is nothing to compare.',
    '사용처 표에서 최신이 아닌 덱(구버전·덱에서 고침·충돌)을 골라 주세요.':
        'In the where-used table, pick a deck that is not Latest (Outdated, Edited in deck, or Conflict).',
    '표에서 견줄 줄을 먼저 골라 주세요.':
        'First pick the row to compare in the table.',
    'ID 를 복사했습니다: {0}':
        'Copied ID: {0}',
    '새 모음':
        'New collection',
    '고른 {0}장을 넣을 모음의 이름:':
        'Name of the collection to add the {0} selected slides to:',
    "모음 '{name}' 에 {0}장을 넣었습니다 ({1}장).":
        "Added {0} slides to collection '{name}' ({1} slides).",
    '모음 이름 바꾸기':
        'Rename collection',
    '새 이름:':
        'New name:',
    '모음 지우기':
        'Delete collection',
    "모음 '{name}' 을(를) 지웁니다. 슬라이드는 그대로 남습니다. 계속할까요?":
        "Collection '{name}' will be deleted. The slides stay as they are. Continue?",
    '분류 이름 바꾸기':
        'Rename category',
    "'{old}' 의 새 이름 (이미 있는 분류 이름을 적으면 그 분류로 합쳐집니다):":
        "New name for '{old}' (entering an existing category name merges into that category):",
    '키워드 이름 바꾸기':
        'Rename keyword',
    "'{old}' 의 새 이름:":
        "New name for '{old}':",
    '{0}장':
        '{0} slides',
    '제안대로 확정 ({what})':
        'Confirm as suggested ({what})',
    '역할 없음':
        'No role',
    '정해 둔 역할을 지웁니다. 제목에 역할을 나타내는 낱말이 있으면 제안은 다시 붙습니다':
        'Clears the assigned role. If the title contains a word that indicates a role, the suggestion comes back',
    '왼쪽 트리에 이 덱이 없습니다: {0}':
        'This deck is not in the left tree: {0}',
    ' ({0}장)':
        ' ({0} slides)',
    '≈ 비슷한 슬라이드 보기':
        '≈ View similar slides',
    '열린 덱에 넣기{n}\tCtrl+Enter':
        'Insert into open deck{n}\tCtrl+Enter',
    '덱 빌더에 추가{n}':
        'Add to Deck Builder{n}',
    '계보 보기…':
        'View lineage…',
    '이 덱에 든 r{here} 를 최신으로 올리기':
        'Make r{here} in this deck the latest',
    '★ 즐겨찾기에서 빼기':
        '★ Remove from Favorites',
    '★ 즐겨찾기에 추가':
        '★ Add to Favorites',
    '모음에 넣기{n}':
        'Add to collection{n}',
    '새 모음…':
        'New collection…',
    '이 모음에서 빼기{n}':
        'Remove from this collection{n}',
    '키워드·메모…{n}\tF2':
        'Keywords and note…{n}\tF2',
    '역할{n}':
        'Role{n}',
    '분류 바꾸기…{n}':
        'Change category…{n}',
    '이 덱에서 빼기{0}\tDel':
        'Remove from deck{0}\tDel',
    ' ({k}장)':
        ' ({k} slides)',
    '라이브러리에서 제외{n}':
        'Remove from library{n}',
    '라이브러리에서 제외{n}\tDel':
        'Remove from library{n}\tDel',
    '이 덱의 ':
        "This deck's ",
    '이 덱의 {at} 을 최신 슬라이드로 교체':
        'Replace {at} in this deck with the latest slide',
    '이 덱의 {at} 을 ':
        "This deck's {at}: ",
    'ID 복사\tCtrl+C':
        'Copy ID\tCtrl+C',
    '{where}다른 Rev 로 교체':
        '{where}Replace with another Rev',
    '   — 파일이 보관되어 있지 않음':
        '   — file not kept',
    "고른 덱의 장을 최신이 아니라 이 Rev 의 내용으로 바꿉니다. 바꾼 뒤 그 장은 '구버전'으로 보입니다.":
        "Replaces the slide in the selected deck with this Rev's content instead of the Latest. Afterwards that slide shows as 'Outdated'.",
    '덱 {0}곳의 {1}장':
        '{1} slides in {0} decks',
    '충돌: {where}{at} → 새 Rev 로 올리기':
        'Conflict: {where}{at} → Save as new Rev',
    '충돌: 새 Rev 로 올리기':
        'Conflict: Save as new Rev',
    '충돌: {where}{at} → 새 ID 로 만들기':
        'Conflict: {where}{at} → Create as new ID',
    '충돌: 새 ID 로 만들기':
        'Conflict: Create as new ID',
    '  (복제해서 고친 장이면 이것)':
        '  (this one if duplicated and edited)',
    '충돌: {where}{at} → 중간 Rev 로 끼워 넣기…':
        'Conflict: {where}{at} → Insert as middle Rev…',
    '충돌: 중간 Rev 로 끼워 넣기':
        'Conflict: Insert as middle Rev',
    '이 장이 최신보다 오래된 판을 고친 것이면: 최신 위에 올리지 않고 고른 Rev 다음에 넣습니다. 뒤 번호는 밀리고 최신은 그대로입니다.':
        'If this slide is an edit of a Rev older than the latest: it is inserted after the chosen Rev instead of on top of the latest. Later numbers shift up and the latest stays the same.',
    '덱이 있는 폴더 열기':
        'Open deck folder',
    '이 덱의 슬라이드 보기 (#{0} 로)':
        'View slides of this deck (at #{0})',
    '파일 열기':
        'Open file',
    '폴더 열기':
        'Open folder',
    '☁ 이 PC 로 받아서 읽기 ({0})':
        '☁ Download to this PC and read ({0})',
    '☁ 받는 중…':
        '☁ Downloading…',
    '☁ 이 폴더의 못 읽은 PPT {0}개 이 PC 로 받기 ({1})':
        '☁ Download {0} unread PPT files in this folder to this PC ({1})',
    '이 폴더의 덱은 고쳐도 됨 (교체 대상 ✎)':
        'Decks in this folder may be edited (update folder ✎)',
    "이 폴더의 덱은 고쳐도 됨 — 상위 폴더 '{0}' 에서 정함":
        "Decks in this folder may be edited — set by parent folder '{0}'",
    '모음 이름 바꾸기…':
        'Rename collection…',
    '분류 이름 바꾸기…':
        'Rename category…',
    '키워드 이름 바꾸기…':
        'Rename keyword…',
    '이 키워드 떼기 (모든 슬라이드에서)':
        'Remove this keyword (from all slides)',
    '교체 대상 폴더':
        'Update folders',
    "'{name}' 폴더(하위 폴더 포함)의 덱 {0}개를 교체 대상으로 합니다.\n\n다음 스캔 때 이 덱들에 태그를 적고(먼저 백업), [구버전 최신화]가 구버전 슬라이드를 바꿀 수 있게 됩니다.\n앞으로 이 폴더 안에 생기는 폴더도 함께 대상이 됩니다.":
        "Marks folder '{name}' (including subfolders) as an update folder ({0} decks).\n\nOn the next scan, tags are written to these decks (backed up first), so [Update outdated] can change their outdated slides.\nFolders created inside this folder later are included too.",
    '\n\n이 안에 따로 정해 둔 교체 대상 폴더 {0}개는 이 폴더로 합쳐집니다.':
        '\n\n{0} update folders set separately inside this one are merged into this folder.',
    '\n\n계속할까요?':
        '\n\nContinue?',
    "'{name}' 폴더를 교체 대상에 넣었습니다. 태그를 적을 덱이 있으면 할 일 줄에 나옵니다.":
        "Folder '{name}' set as an update folder. If there are decks to tag, they appear in the To do bar.",
    "'{name}' 폴더를 교체 대상에서 뺐습니다. 덱에 적힌 태그는 그대로 두고, 일괄 교체에서만 빠집니다.":
        "Folder '{name}' removed from the update folders. Tags written in decks stay as they are; it is only excluded from bulk replace.",
    '나란히 비교…':
        'Compare side by side…',
    '라이브러리 탭에서 이 덱의 #{index} 보기':
        'View #{index} of this deck in the Library tab',
    '라이브러리 탭에서 {sid} 보기 (전체 목록)':
        'View {sid} in the Library tab (full list)',
    '확인하지 못함 ({0})':
        'Could not check ({0})',
    '보관 정리를 하지 못했습니다: ':
        'Could not clean up the archive: ',
    '보관분 정리 — {0} — {1} 비움':
        'Archive cleanup — {0} — freed {1}',
    ' (지금 {0:.2f}GB / 한도 {1:g}GB)':
        ' (now {0:.2f}GB / limit {1:g}GB)',
    '오래 안 쓴 슬라이드 빼기':
        'Remove long-unused slides',
    '   {sid}  마지막 사용 {day}  {0}  {1}':
        '   {sid}  Last used {day}  {0}  {1}',
    '한도를 맞추려면 오래 안 쓴 슬라이드 {0}장({1})을 빼야 합니다.\n마지막으로 쓰인 날이 오래된 순입니다:\n{lines}':
        'To meet the limit, {0} long-unused slides ({1}) must be removed.\nOldest last use first:\n{lines}',
    '{0}장을 뺐습니다.':
        'Removed {0} slides.',
    '동영상·오디오 슬라이드 빼기':
        'Remove video/audio slides',
    '동영상·오디오가 든 슬라이드 {0}장({1})을 라이브러리에서 뺍니다.\n{lines}':
        'Removes {0} slides containing video or audio ({1}) from the library.\n{lines}',
    '\n   … 외 {0}장':
        '\n   … and {0} more slides',
    "\n\n다시 등록하지 않습니다. 덱에 든 장은 그대로이며 덱 보기에 회색 칸 '동영상'으로 보이고, 다른 덱에 넣을 때는 [열린 덱에 넣기 → 이 덱에 든 모습 그대로]로 덱 파일에서 복사합니다.\n\n  · 보관 후 삭제: 파일을 제외 보관으로 옮기고 보관 기한이 지나면 지웁니다 (그때까지 [제외한 슬라이드…]에서 되살릴 수 있음)\n  · 바로 삭제: 지금 완전히 지워 용량을 바로 비웁니다 (덱에 그대로 있으니 규칙을 끄고 다시 스캔하면 다시 등록됨)":
        "\n\nThey will not be registered again. Slides already in decks stay as they are and appear in the deck view as a gray 'video' cell; when inserting into another deck, they are copied from the deck file with [Insert into open deck → As it is in this deck].\n\n  · Archive, then delete: moves the files to the removed-slide archive and deletes them after the retention period (until then you can restore them from [Removed slides…])\n  · Delete now: deletes them permanently right away to free space (they remain in the decks, so turning the rule off and rescanning registers them again)",
    '보관 후 삭제':
        'Archive, then delete',
    '바로 삭제':
        'Delete now',
    '취소':
        'Cancel',
    '동영상 제외':
        'Remove videos',
    ' (바로 삭제)':
        ' (delete right away)',
    ' (제외 보관)':
        ' (removed-slide archive)',
    '동영상·오디오 슬라이드 {0}장을 뺐습니다.':
        'Removed {0} video/audio slides.',
    '자동으로 정할 수 없는 충돌: 구버전 슬라이드를 덱에서 고쳤거나, 두 덱이 같은 Rev 를 서로 다르게 고친 것. 현황 탭에서 새 Rev 로 올릴지, 새 슬라이드로 만들지 정합니다':
        'Conflicts that cannot be decided automatically: an outdated slide edited in a deck, or two decks that edited the same Rev differently. In the Status tab, choose whether to save as a new Rev or create a new slide',
    '⚠ 확인이 필요한 것 {n_conflict}건':
        '⚠ {n_conflict} need checking',
    '교체 대상 폴더의 덱에 라이브러리 최신이 아닌 슬라이드가 들어 있습니다. 현황 탭에서 비교하고 교체합니다':
        "Decks in update folders contain slides that are not the library's latest. Compare and replace them in the Status tab",
    '작업 덱에 구버전 {n_stale}장':
        '{n_stale} outdated slides in working decks',
    '등록·개정 {0}건':
        '{0} registrations/revisions',
    '태그 적을 덱 {0}개':
        '{0} decks to tag',
    '없어진 파일의 슬라이드 {0}건':
        '{0} slides of missing files',
    '되살릴 것 {0}건':
        '{0} to restore',
    '쓰는 덱이 없는 Rev 정리 {0}개':
        'Clean up {0} Revs not used by any deck',
    '⟳ 스캔하면: ':
        '⟳ On scan: ',
    ' (약 {0}분)':
        ' (about {0} min)',
    '누르면 [다시 스캔]과 같습니다. 덱에서 고친 슬라이드도 이때 새 Rev 가 됩니다. 무엇을 할지 먼저 보여 주고 확인을 받습니다':
        'Same as [Rescan]. Slides edited in decks also become new Revs now. It first shows what will be done and asks for confirmation',
    '쓰는 덱이 없는 Rev {0}개 — 자동 정리 안 함':
        '{0} Revs not used by any deck — no auto-cleanup',
    '덱이 쓰는 슬라이드가 라이브러리의 절반도 안 됩니다. 덱을 제대로 읽지 못했을 수 있어 자동으로 정리하지 않았습니다. 스캔 폴더와 건너뛴 파일을 확인하세요. 정말 빼려면 개정 이력 표의 오른쪽 클릭 → [rN 만 라이브러리에서 제외]':
        "Decks use less than half of the library's slides. The decks may not have been read properly, so nothing was cleaned up automatically. Check the scan folders and skipped files. To really remove, right-click in the revision history table → [Remove only rN from library]",
    '다 받으면 자동으로 읽습니다. 그동안 계속 쓰셔도 됩니다':
        'It is read automatically once downloaded. You can keep working meanwhile',
    '☁ OneDrive 에서 받는 중… {0}개 남음':
        '☁ Downloading from OneDrive… {0} left',
    '☁ 아직 못 읽은 PPT {0}개 (OneDrive 에만 있음)':
        '☁ {0} PPT files not read yet (only in OneDrive)',
    'OneDrive 에만 있어 이 PC 에 내용이 없는 PPT 입니다. 누르면 골라서 이 PC 로 받고, 다 받으면 자동으로 읽습니다':
        'PPT files only on OneDrive, with no content on this PC. Click to pick and download them to this PC; they are read automatically once all are downloaded',
    '읽지 못한 파일. 누르면 목록과 까닭을 봅니다':
        'Files that could not be read. Click to see the list and reasons',
    '건너뛴 파일 {0}개':
        '{0} skipped files',
    '다른 PC 에서 열려 있거나 PowerPoint 가 응답하지 않아, 이번 확인에서 고친 것을 올리지 않은 덱. 이 PC 의 PowerPoint 에 열린 덱은 닫지 않아도 읽습니다':
        'Decks whose edits were not picked up in this check because they are open on another PC or PowerPoint is not responding. Decks open in PowerPoint on this PC are read without closing them',
    '열려 있어 건너뛴 덱 {0}개':
        '{0} open decks skipped',
    '💾 라이브러리 {0:.1f}GB — 한도 {limit:g}GB 초과. 오래 안 쓴 슬라이드 {1}장({2})을 빼면 맞음':
        '💾 Library {0:.1f}GB — over the {limit:g}GB limit. Removing {1} long-unused slides ({2}) fits it',
    '덱 백업·제외 보관은 이미 지웠습니다. 누르면 마지막으로 쓰인 날이 오래된 순으로 뺄 슬라이드 목록을 보여 주고 확인한 뒤 뺍니다 (ID 단위, 바로 삭제. 뺀 뒤의 새 덱에 나타나면 다시 등록됩니다)':
        'Deck backups and the removed-slide archive are already deleted. Click to see slides to remove, ordered by last use (oldest first), and confirm before removing (by ID, deleted immediately; they are registered again if they appear in a new deck afterwards)',
    '💾 라이브러리 {0:.1f}GB — 한도 {limit:g}GB 초과':
        '💾 Library {0:.1f}GB — over the {limit:g}GB limit',
    "뺄 수 있는 것을 다 빼도 한도를 넘습니다. 설정의 [용량·보관]에서 한도를 올리거나, 목록을 '용량 큰 순'으로 놓고 안 쓰는 슬라이드를 제외하세요":
        "Even removing everything removable stays over the limit. Raise the limit under [Storage and retention] in Settings, or sort the list by 'Largest size' and remove slides you do not use",
    '🎬 동영상·오디오가 든 슬라이드 {0}장({1})이 라이브러리에 있음':
        '🎬 {0} slides with video/audio ({1}) are in the library',
    "등록 규칙이 '동영상·오디오는 등록하지 않음'인데 전에 등록된 것입니다. 누르면 목록을 보고 한 번에 뺍니다 (다른 덱에 넣을 때는 덱 보기에서 [열린 덱에 넣기 → 이 덱에 든 모습 그대로])":
        "The registration rule is 'Do not register video or audio', but these were registered earlier. Click to see the list and remove them at once (to insert into another deck, use [Insert into open deck → As it is in this deck] in the deck view)",
    'ⓘ 할 일':
        'ⓘ To do',
    '덱이 바뀌었는지 확인하는 중…':
        'Checking whether decks changed…',
    '마지막 확인 {0}':
        'Last checked {0}',
    '다시 확인':
        'Re-check',
    '덱이 바뀌었는지 지금 다시 확인합니다 (PowerPoint 없이 읽기만, 몇 초)':
        'Re-checks whether decks changed now (read-only, without PowerPoint, a few seconds)',
    '이 알림을 닫습니다. 할 일의 내용이 바뀌면 다시 나타납니다 (현황 탭에서는 언제나 볼 수 있습니다)':
        'Dismisses this notice. It reappears when the to-do content changes (always visible in the Status tab)',
    'OneDrive 에만 있는 PPT {0}개(총 {1})를 이 PC 로 받습니다.\n\n':
        'Downloads {0} PPT files only on OneDrive (total {1}) to this PC.\n\n',
    '   … 외 {0}개\n':
        '   … and {0} more\n',
    "\n'이 장치에 항상 유지'로 바뀌어 앞으로도 이 PC 에 남습니다. 폴더 안의 다른 파일은 받지 않습니다.\n받는 것은 OneDrive 가 뒤에서 하므로 그동안 계속 쓰셔도 됩니다. 다 받으면 자동으로 읽습니다.\n\n받을까요?":
        "\nIt switches to 'Always keep on this device' and stays on this PC from now on. Other files in the folder are not downloaded.\nOneDrive downloads in the background, so you can keep working. It is read automatically when done.\n\nDownload?",
    '다음 파일은 받게 하지 못했습니다:\n':
        'These files could not be downloaded:\n',
    '☁ OneDrive 에서 다 받았습니다. 읽어서 사용처에 넣는 중…':
        '☁ Everything downloaded from OneDrive. Reading and adding to where used…',
    '30분이 지나도 OneDrive 가 다 받지 못했습니다 ({left}개).\nOneDrive 가 켜져 있고 로그인되어 있는지 확인하세요. 다 받은 뒤 [다시 확인]을 누르면 읽습니다.':
        'OneDrive did not finish downloading after 30 minutes ({left} left).\nCheck that OneDrive is running and signed in. Click [Re-check] after the download finishes to read them.',
    '☁ OneDrive 에서 받는 중… {left}개 남음 (그동안 계속 쓰셔도 됩니다)':
        '☁ Downloading from OneDrive… {left} left (you can keep working meanwhile)',
    '구성안 {0}번 자리에 {1}장을 넣었습니다 ({2}장)':
        'Inserted {1} slides at position {0} of the outline ({2} slides)',
    '지금 구성안의 {0}장을 비우고 불러올까요?':
        'Clear the {0} slides in the current outline and load?',
    '덱을 읽지 못했습니다.\n{path}\n({e})':
        'Could not read the deck.\n{path}\n({e})',
    '{0}_최신_{1}.pptx':
        '{0}_latest_{1}.pptx',
    '{0}\n덱 {1}장 중 라이브러리에 있는 {2}장을 덱의 순서대로 담았습니다. [PPT 만들기]를 누르면 모두 라이브러리 최신 Rev 로 들어갑니다.':
        "{0}\nOf the deck's {1} slides, the {2} that are in the library were added in deck order. [Make PPT] puts them all in at the library's latest Rev.",
    '· 이 덱에 구버전으로 들어 있던 {0}장은 최신 Rev 로 바뀌어 들어갑니다: ':
        '· {0} slides that were outdated in this deck are replaced with the latest Rev: ',
    '· 이 덱에서 고친 {0}장은 고친 내용 대신 라이브러리 최신이 들어갑니다. 고친 것을 살리려면 덱을 닫고 [다시 스캔]으로 먼저 새 Rev 로 올리세요: ':
        "· {0} slides edited in this deck get the library's latest instead of your edits. To keep the edits, close the deck and [Rescan] first to raise them as a new Rev: ",
    '· 라이브러리에 없는 {0}장(표지·목차·간지, 아직 등록하지 않은 새 슬라이드)은 빠집니다: #':
        '· {0} slides not in the library (cover, table of contents, section divider, new unregistered slides) are left out: #',
    '· 숨긴 슬라이드 {0}장도 담았습니다. 새 덱에서는 보이는 상태로 들어갑니다.':
        '· Also included {0} hidden slides. They appear as visible in the new deck.',
    "\n서식(마스터)은 이 덱의 것을 쓰고, 만들 파일은 바탕 화면의 '{0}' 으로 정해 두었습니다. 필요하면 바꾸세요.":
        "\nThe template (master) of this deck is used, and the file to build is set to '{0}' on the desktop. Change it if needed.",
    '{0} 에서 {1}장을 담음 · 구버전 {2}장은 최신으로':
        '{1} slides taken from {0} · {2} outdated slides updated to latest',
    '지난 덱에서 시작':
        'Start from a previous deck',
    '↔ 넓은 창':
        '↔ Wide window',
    '스캔·교체가 진행 중입니다. 지금 닫으면 하던 일이 끊기고 PowerPoint 가 남을 수 있습니다.\n그래도 닫을까요?':
        'A scan or replace is in progress. Closing now interrupts the work and may leave PowerPoint running.\nClose anyway?',
    '그림 만들기를 마치는 중…':
        'Finishing previews…',
    '⌕  ID · 제목 · 본문 · 파일 이름 검색':
        '⌕  Search ID · title · text · file name',
    '라이브러리  (더블클릭 = 구성안 끝에 추가, 오른쪽으로 끌어다 놓기 = 그 자리에 추가)':
        'Library  (double-click = add to end of outline, drag to the right = add at that spot)',
    '▲ 위로':
        '▲ Up',
    '▼ 아래로':
        '▼ Down',
    '✕ 빼기':
        '✕ Remove',
    '모두 비우기':
        'Clear all',
    '지난 덱에서 시작…':
        'Start from a past deck…',
    '구성안 열기…':
        'Open outline…',
    '구성안 저장…':
        'Save outline…',
    '새 덱_{0}.pptx':
        'New deck_{0}.pptx',
    '찾기…':
        'Find…',
    '서식(마스터)을 가져올 파일':
        'File to take the template (master) from',
    'PPT 만들기':
        'Make PPT',
    '서식 파일의 슬라이드는 쓰지 않고 마스터만 가져옵니다. 원본 서식 파일은 수정하지 않습니다.':
        'Only the master is taken from the template file; its slides are not used. The original template file is not modified.',
    '다음에 넣을 만한 것':
        'Suggested next',
    "추천을 한 역할로 좁힙니다. '없음'이 붙은 것은 지금 구성안에 그 역할의 장이 없다는 뜻입니다\n(역할을 정했거나 제안이 붙은 슬라이드만 셉니다).":
        "Narrows suggestions to one role. 'None' means the current outline has no slide with that role\n(only slides with an assigned or suggested role are counted).",
    '고른 것 넣기':
        'Insert selected',
    '추천에서 고른 슬라이드를 구성안에서 고른 장 바로 다음에(고른 장이 없으면 맨 끝에) 넣습니다. 더블클릭·끌어다 놓기도 됩니다.':
        'Inserts the slide chosen in the suggestions right after the slide selected in the outline (at the end if none is selected). Double-click or drag and drop also work.',
    '{0}.  {1}  (라이브러리에 없음)':
        '{0}.  {1}  (not in library)',
    '구성안  {0}장  (끌어서 순서 변경 · 왼쪽에서 끌어다 놓으면 그 자리에 들어감)':
        'Outline  {0} slides  (drag to reorder · drag from the left to drop it in place)',
    '모든 역할':
        'All roles',
    '{label}  {0}장':
        '{label}  {0} slides',
    '{label}  없음':
        '{label}  none',
    '구성안에 슬라이드를 담으면, 그 다음에 넣을 만한 것을 여기에 보여 줍니다.':
        'Add slides to the outline and suggestions for what to add next appear here.',
    '준비하는 중…':
        'Preparing…',
    ' (구성안에서 고른 장)':
        ' (slide selected in the outline)',
    ' (구성안의 마지막 장. 다른 장을 고르면 그 장 기준)':
        ' (last slide of the outline. Choosing another slide uses that one)',
    '기준: {anchor} 의 다음 장':
        'Reference: slide after {anchor}',
    '\n구성안에 없는 역할: {0}  (역할을 아는 {known}장 기준)':
        '\nRoles missing from the outline: {0}  (based on {known} slides with known roles)',
    '\n추천할 것이 없습니다':
        '\nNothing to recommend',
    ' (이 역할의 슬라이드 중에서는)':
        ' (among slides with this role)',
    '{sid} · {0}\n바로 뒤 = 기준 장의 다음 장으로 쓰인 횟수 · 같은 덱 = 구성안의 장과 함께 든 덱 수 · 주제 = 구성안 전체의 내용과 가까운 정도':
        "{sid} · {0}\nRight after = times used as the slide following the reference slide · Same deck = number of decks that also hold the outline's slides · Topic = closeness to the whole outline's content",
    '\n같은 장표인데 따로 등록된 것 (숨김): {0}':
        '\nSame slide registered separately (hidden): {0}',
    '구성안에 추가: {sid} ({0}장)':
        'Added to outline: {sid} ({0} slides)',
    '서식을 가져올 파일':
        'Template file to use',
    '만들 파일':
        'File to create',
    '구성안 저장':
        'Save outline',
    '구성안 (*.slidelist)':
        'Outline (*.slidelist)',
    '새 구성안.slidelist':
        'New outline.slidelist',
    '구성안 열기':
        'Open outline',
    '구성안에 슬라이드를 먼저 추가해 주세요.':
        'Add slides to the outline first.',
    '서식을 가져올 파일을 찾을 수 없습니다.':
        'The file to take the template from was not found.',
    '만들 파일이 서식 파일과 같습니다. 다른 이름을 지정해 주세요.':
        'The file to create is the same as the template file. Specify a different name.',
    '이미 있는 파일입니다. 덮어쓸까요?\n{out}':
        'The file already exists. Overwrite?\n{out}',
    '{n}/{total}  {sid} 넣는 중…':
        '{n}/{total}  Adding {sid}…',
    '실패':
        'Failed',
    '완료: {result}':
        'Done: {result}',
    '{0}장으로 만들었습니다.\n{result}\n\n지금 열까요?':
        'Created with {0} slides.\n{result}\n\nOpen it now?',
    '덱의 Rev':
        'Deck Rev',
    '최신 Rev':
        'Latest Rev',
    '교체 대상 덱':
        'Updatable deck',
    '작업 결과가 여기에 표시됩니다.':
        'Results of the work appear here.',
    '라이브러리에서 고친 것 체크인':
        'Check in edits made in the library',
    '화면에서 체크인':
        'Check in',
    '구버전 최신화 (교체 대상 덱)':
        'Update outdated (updatable decks)',
    '선택한 것 비교…':
        'Compare selected…',
    '표에서 고른 줄의 덱에 든 것과 라이브러리 최신을 나란히 놓고 봅니다.':
        "Compares the deck's version of the row picked in the table side by side with the library latest.",
    '교체 되돌리기…':
        'Undo replace…',
    '덱을 고치기 직전의 백업(덱마다 가장 최근 1개)으로 되돌립니다.':
        'Reverts the deck to the backup made just before it was edited (the most recent one per deck).',
    '작업 기록…':
        'Activity log…',
    '등록·개정·교체·제외 등 지금까지 한 일을 봅니다.':
        'View everything done so far: registration, revision, replacement, removal, etc.',
    '충돌: 선택한 것을 새 Rev 로 올리기':
        'Conflict: save selected as new Rev',
    '충돌: 선택한 것을 새 ID 로 만들기':
        'Conflict: create selected as new ID',
    '충돌: 중간 Rev 로 끼워 넣기…':
        'Conflict: insert as middle Rev…',
    '고친 장이 최신보다 오래된 것일 때: 최신 위에 올리지 않고 고른 Rev 다음에 끼워 넣습니다. 뒤 Rev 의 번호는 하나씩 밀리고 최신은 그대로입니다.':
        'When the edited slide is older than the latest: it is inserted after the chosen Rev instead of on top of the latest. Later Revs are renumbered one up and the latest stays as it is.',
    '모두':
        'All',
    '충돌만':
        'Conflicts only',
    '구버전만':
        'Outdated only',
    '덱에서 고침만':
        'Edited in deck only',
    '교체 대상 덱만':
        'Updatable decks only',
    '✎ 교체 대상 폴더의 덱만 봅니다 (고칠 수 있는 곳). 그 밖의 덱은 보기만 하는 곳입니다.':
        '✎ Shows only decks in update folders (where they can be edited). Other decks are view-only.',
    '최신이 아닌 사용처':
        'Where used, not Latest',
    '보이는 줄 {0} / 전체 {1}':
        'Visible rows {0} / total {1}',
    '같은 덱에 이 ID 의 원래 내용이 그대로 있는데 이 장은 내용이 다릅니다. PowerPoint 에서 복제하면 태그(ID)도 함께 복제됩니다.\n복제해서 다른 내용으로 고친 장이면 [새 ID 로 만들기], 같은 장표를 고친 것이면 [새 Rev 로 올리기]':
        "This ID's original content is still in the same deck, but this slide's content differs. Duplicating in PowerPoint duplicates the tag (ID) too.\nIf you duplicated it and edited it into different content, [Create as new ID]; if you edited the same slide, [Save as new Rev]",
    '라이브러리 원본을 직접 고친 것(다음 [다시 스캔] 때 새 Rev 가 됩니다): ':
        'Library source files edited directly (they become a new Rev on the next [Rescan]): ',
    '\n원본 파일에 문제가 있는 것: {0} ({1})':
        '\nFiles with problems in the source: {0} ({1})',
    "\n덱에서 고친 슬라이드('덱에서 고침', 표의 맨 아래)는 [다시 스캔] 때 자동으로 새 Rev 가 되므로 따로 할 일이 없습니다. '충돌'(표의 맨 위)은 구버전을 고친 경우처럼 자동으로 정할 수 없는 것입니다. 줄을 골라 위의 '충돌:' 버튼으로 정하거나, 고친 내용을 버리려면 라이브러리 탭의 사용처 표에서 최신 슬라이드로 교체하세요.":
        "\nSlides edited in a deck ('Edited in deck', bottom of the table) automatically become a new Rev on [Rescan], so there is nothing to do. 'Conflict' (top of the table) is what cannot be decided automatically, such as an edit of an outdated Rev. Pick a row and use the 'Conflict:' buttons above, or to discard the edits, replace with the latest slide from the where-used table on the Library tab.",
    '구버전 최신화: 교체 대상 덱 전체':
        'Update outdated: all updatable decks',
    '구버전 최신화: 고른 {n}장':
        'Update outdated: {n} selected slides',
    '표에서 고른 구버전 줄만 라이브러리 최신으로 바꿉니다. 교체 대상 폴더 밖의 덱이어도 직접 골랐으므로 바꿉니다.':
        'Replaces only the Outdated rows picked in the table with the library latest. Decks outside the update folders are replaced too, since you picked them directly.',
    '교체 대상 폴더의 덱에 든 구버전을 모두 최신으로 바꿉니다. 일부만 바꾸려면 표에서 구버전인 줄을 먼저 고르세요 (Ctrl·Shift 로 여러 줄).':
        'Replaces all outdated slides in decks in the update folders with the latest. To replace only some, pick the Outdated rows in the table first (Ctrl·Shift for several rows).',
    '구버전 최신화 (교체 대상 덱 전체)':
        'Update outdated (all updatable decks)',
    "표에서 상태가 '충돌'인 줄을 먼저 골라 주세요.":
        "First pick a row whose state is 'Conflict' in the table.",
    '끼워 넣기는 한 장씩 합니다. 한 장만 골라 주세요.':
        'Insert is done one slide at a time. Pick just one.',
    '이 장의 슬라이드를 찾지 못했습니다. [다시 스캔] 후 다시 해 주세요.':
        'The slide for this item was not found. [Rescan] and try again.',
    '맨 앞':
        'At the start',
    'r{after} ({0} · {1}) 다음':
        'After r{after} ({0} · {1})',
    '{head}   →   이 장이 새 r{0},  {shift}':
        '{head}   →   this slide becomes new r{0},  {shift}',
    '{sid} · Rev {cur}까지 있음.  {0} #{index} (태그 r{tagged}, 덱 날짜 {1})\n이 장을 어느 Rev 다음에 끼워 넣을까요? 최신은 그대로이고 뒤 번호만 밀립니다.\n(덱의 날짜로 짐작한 자리를 골라 두었습니다)':
        "{sid} · has up to Rev {cur}.  {0} #{index} (tag r{tagged}, deck date {1})\nAfter which Rev should this slide be inserted? The latest stays as it is and only later numbers shift.\n(The position guessed from the deck's date is preselected)",
    '지금의 최신 Rev 위에 새 Rev 로 올립니다. 다른 덱의 지금 최신본은 구버전이 됩니다.':
        'Saved as a new Rev on top of the current Latest Rev. The current Latest in other decks becomes outdated.',
    '별개의 새 슬라이드(새 ID)로 등록합니다. 원래 슬라이드는 그대로입니다.':
        'Registers it as a separate new slide (new ID). The original slide stays as it is.',
    '이 장을 r{after} 다음(새 r{0})에 끼워 넣고 뒤 Rev 번호를 하나씩 밉니다. 최신은 그대로입니다.\n옛 번호의 태그가 남은 덱은 내용으로 알아보고 다음 스캔 때 태그를 고쳐 적습니다.':
        "This slide is inserted after r{after} (as new r{0}) and later Rev numbers shift up by one. Latest stays as it is.\nDecks that still carry an older number's tag are recognized by content, and their tags are rewritten on the next scan.",
    '   … 외 {0}장\n':
        '   … and {0} more slides\n',
    '{0}장을 처리합니다.\n{names}\n{what}\n\n이 PC 의 PowerPoint 에 열려 있는 덱은 닫지 않아도 됩니다 (태그를 열린 문서에 적고, 저장은 PowerPoint 가 합니다).\n닫혀 있는 덱은 먼저 백업한 뒤 파일에 적습니다. 계속할까요?':
        'Processing {0} slides.\n{names}\n{what}\n\nDecks open in PowerPoint on this PC do not need to be closed (tags are written to the open document, and PowerPoint does the saving).\nClosed decks are backed up first, then written to the file. Continue?',
    '처리 중… PowerPoint 를 구동합니다':
        'Working… starting PowerPoint',
    'r{new} 로 끼워 넣음. ':
        'Inserted as r{new}. ',
    '건너뜀: {e}':
        'skipped: {e}',
    '오류: {0}: {e}':
        'Error: {0}: {e}',
    '{title}: 끝났습니다':
        '{title}: finished',
    '\n\n실행할까요? 덱은 먼저 백업합니다.':
        '\n\nRun it? Decks are backed up first.',
    ', 제외 보관 {0:.0f}MB':
        ', removed-slide archive {0:.0f}MB',
    '용량·보관 설정을 저장했습니다.':
        'Storage and retention settings saved.',
    '설정이 바뀌지 않았습니다.':
        'Settings were not changed.',
    '스캔 폴더에서 빠지는 곳:\n':
        'Removed from scan folders:\n',
    '\n\n이곳에서만 쓰이던 슬라이드 {0}건(약 {1:.0f}MB)을 라이브러리에서 제외합니다.\n{sample}':
        '\n\nRemoves {0} slides used only here (about {1:.0f}MB) from the library.\n{sample}',
    '\n\n이 폴더를 나중에 스캔 폴더에 다시 넣으면, 이 슬라이드들을 복구할지 그때 묻습니다.\n용량을 비우려면 [제외한 슬라이드…]에서 완전히 삭제하세요.\n계속할까요?  [아니요]를 누르면 설정을 바꾸지 않습니다.':
        '\n\nIf you add this folder back to the scan folders later, you will be asked then whether to recover these slides.\nTo free space, delete them permanently from [Removed slides…].\nContinue?  Press [No] to leave the settings unchanged.',
    '스캔 폴더 변경':
        'Change scan folders',
    '설정을 바꾸지 않았습니다.':
        'Settings were not changed.',
    '새 라이브러리 폴더 (비어 있는 폴더. 이 창의 [새 폴더]로 만들어 골라도 됩니다)':
        'New library folder (an empty folder. You can also create one with [New folder] in this window)',
    '옮길 곳의 빈 공간이 모자랍니다 (필요 {0}).':
        'Not enough free space at the destination (needed {0}).',
    '라이브러리 폴더를 옮깁니다.\n\n지금:  {old}\n옮길 곳:  {new}\n크기:  {0} (파일 {1}개)\n\n':
        'Moves the library folder.\n\nCurrent:  {old}\nNew location:  {new}\nSize:  {0} ({1} files)\n\n',
    '같은 드라이브라 폴더를 바로 옮깁니다.':
        'Same drive, so the folder is moved directly.',
    '다른 드라이브라 파일을 복사하고, 파일 수와 크기를 확인한 뒤 원래 폴더를 지웁니다. 몇 분 걸릴 수 있습니다.':
        'Different drive, so the files are copied, the file count and size are checked, then the original folder is deleted. This may take a few minutes.',
    '\nOneDrive 폴더 밖으로 옮기면 OneDrive(클라우드)에서는 지워집니다 (OneDrive 휴지통에 한동안 남습니다).':
        '\nMoving it outside the OneDrive folder removes it from OneDrive (cloud); it stays in the OneDrive recycle bin for a while.',
    '\n\n발표자료 덱과 대장의 기록은 그대로입니다. 계속할까요?':
        '\n\nThe decks in your presentation folders and the index records stay as they are. Continue?',
    '라이브러리를 옮길 준비를 하고 있습니다…':
        'Preparing to move the library…',
    '다른 작업이 끝나지 않아 옮기지 못했습니다. 잠시 뒤 다시 해 주세요.':
        'Could not move because another task has not finished. Try again in a moment.',
    '옮기지 못했습니다. 라이브러리는 그대로입니다.\n\n{e}\n\nOneDrive 가 파일을 동기화하는 중이면 잠시 뒤 다시 해 보세요.':
        'Could not move. The library is unchanged.\n\n{e}\n\nIf OneDrive is syncing the files, try again in a moment.',
    '라이브러리 옮기기':
        'Move library',
    '준비 중…  (파일 {0}개, {1})':
        'Preparing…  ({0} files, {1})',
    '파일을 복사하고 있습니다. 확인한 뒤 원래 폴더를 지웁니다.':
        'Copying files. The original folder is deleted after checking.',
    '멈추는 중… 복사한 것은 지우고, 원래 라이브러리는 그대로 둡니다.':
        'Stopping… copied files are deleted and the original library is left as it is.',
    '옮기지 못했습니다. 라이브러리는 그대로입니다.\n\n{0}':
        'Could not move. The library is unchanged.\n\n{0}',
    '\n\n원래 폴더를 다 지우지 못했습니다. 직접 지워 주세요:\n{old}\n({e})':
        '\n\nCould not delete the whole original folder. Delete it yourself:\n{old}\n({e})',
    '옮겼습니다.\n{new}{note}':
        'Moved.\n{new}{note}',
    '이미 스캔 중입니다. 끝난 뒤에 다시 해 주세요.':
        'A scan is already running. Try again when it finishes.',
    '다른 작업(교체·라이브러리 옮기기 등)이 끝난 뒤에 스캔해 주세요.':
        'Scan after the other task (replace, moving the library, etc.) finishes.',
    '스캔 중… 덱을 읽고 있습니다':
        'Scanning… reading decks',
    '새로 넣은 폴더에 예전에 제외한 슬라이드가 {0}건 있습니다.\n':
        'The newly added folder contains {0} previously removed slides.\n',
    '\n보관 중인 것 {0}건 → 원래 ID 와 이력 그대로 되살립니다.\n{1}':
        '\n{0} retained → restored with original ID and history.\n{1}',
    '\n완전히 삭제한 것 {0}건 → 덱에서 다시 읽어 새 슬라이드(새 ID)로 등록합니다.\n{1}':
        '\nPermanently deleted {0} → re-read from decks and registered as new slides (new IDs).\n{1}',
    '\n모두 복구할까요?\n[아니요]를 누르면 계속 제외한 상태로 둡니다.':
        '\nRestore them all?\nClick [No] to keep them removed.',
    '제외한 슬라이드 복구':
        'Restore removed slides',
    '스캔':
        'Scan',
    '스캔 폴더에서 없어진 PPT 파일:\n':
        'PPT files missing from the scan folder:\n',
    '\n이 파일에서만 쓰이던 슬라이드 {0}건(약 {1:.0f}MB)을 라이브러리에서 완전히 삭제합니다. 되살릴 수 없습니다.\n':
        '\n{0} slides (about {1:.0f}MB) used only in this file will be permanently deleted from the library. This cannot be undone.\n',
    "\n파일을 스캔 폴더 밖으로 옮긴 경우도 없어진 것으로 봅니다.\n계속할까요?  [아니요]를 누르면 슬라이드를 남겨 둡니다 ('어느 덱에도 없는 것' 보기에 나옵니다).":
        "\nFiles moved outside the scan folders are also treated as gone.\nContinue?  Click [No] to keep the slides (they show up in the 'Not in any deck' view).",
    '없어진 파일의 슬라이드 삭제':
        'Delete slides of missing files',
    '\n\n진행하는 동안 PowerPoint 를 사용하지 말아 주세요. 중간에 멈춰도 다음 스캔에서 이어서 합니다.\n\n지금 진행할까요?':
        '\n\nDo not use PowerPoint while this runs. If it stops midway, the next scan continues where it left off.\n\nProceed now?',
    '새 슬라이드 등록은 하지 않았습니다.\n\n':
        'New slides were not registered.\n\n',
    '등록은 하지 않고 사용처만 갱신했습니다.':
        'Updated where used only, without registering.',
    '슬라이드 등록 중':
        'Registering slides',
    '쓰는 덱이 없는 Rev 정리 중':
        'Cleaning up Revs not used by any deck',
    '작업 중인 덱(교체 대상 폴더)에 구버전 슬라이드가 {stale}장 있습니다.\n현황 탭의 [구버전 최신화]로 한꺼번에 바꾸거나, 라이브러리 탭의 사용처 표에서 골라 바꿀 수 있습니다.':
        '{stale} outdated slides in working decks (update folders).\nUpdate them all at once with [Update outdated] on the Status tab, or pick them in the where-used table on the Library tab.',
    '건너뛴 파일:\n':
        'Skipped files:\n',
    "\n\n☁ OneDrive 에만 있는 PPT 는 할 일 줄의 '☁ 아직 못 읽은 PPT' 나 트리의 오른쪽 클릭으로 이 PC 에 받으면 읽습니다.":
        "\n\n☁ PPT files only on OneDrive are read once downloaded to this PC, via '☁ PPT not read yet' in the To do bar or right-click in the tree.",
    '분류 바꾸기':
        'Change category',
    '{0}장의 분류 (목록에서 고르거나 새 이름을 입력):':
        'Category for {0} slides (pick from the list or type a new name):',
    '새 ID 로 분리':
        'Split to new ID',
    '개정 이력 표에서 떼어 낼 Rev 를 먼저 골라 주세요.':
        'First pick the Rev to split off in the revision history table.',
    'Rev 가 하나뿐인 슬라이드는 분리할 수 없습니다.':
        'A slide with only one Rev cannot be split.',
    '{sid} 의 Rev {rev} 를 떼어 별개의 새 슬라이드(새 ID)로 만듭니다.\n':
        'Splits Rev {rev} of {sid} off as a separate new slide (new ID).\n',
    '이 Rev 가 최신이므로 {sid} 는 그 앞 Rev 가 다시 최신이 됩니다.\n':
        'Because this Rev is the latest, the Rev before it becomes the latest again for {sid}.\n',
    '이 Rev 를 쓰던 작업 덱의 슬라이드는 태그가 새 ID 로 바뀝니다 (덱은 먼저 백업).\n\n계속할까요?':
        'Slides in working decks that used this Rev get their tags changed to the new ID (decks are backed up first).\n\nContinue?',
    '분리 중… PowerPoint 를 구동합니다':
        'Splitting… starting PowerPoint',
    '{sid} 의 Rev {rev} → {new} (Rev 1)':
        '{sid} Rev {rev} → {new} (Rev 1)',
    '같은 장표인데 따로 등록된 슬라이드를 목록에서 둘 이상 골라 주세요.\n(Ctrl·Shift 를 누른 채 클릭하면 여러 장을 고를 수 있습니다)':
        'Pick two or more slides in the list that are the same slide but registered separately.\n(Hold Ctrl or Shift while clicking to pick several)',
    '한 번에 8개까지 합칠 수 있습니다.':
        'Up to 8 slides can be merged at once.',
    '합치는 중…':
        'Merging…',
    '{0} 을(를) {target} 에 합쳤습니다 (Rev 1 ~ {1}).\n\n덱은 건드리지 않았습니다. 작업 덱의 태그는 다음 [다시 스캔] 때 고쳐 적습니다.\n잘못 합쳤으면 개정 이력에서 Rev 를 골라 [새 ID 로 분리]하면 됩니다.':
        'Merged {0} into {target} (Rev 1 ~ {1}).\n\nDecks were not touched. Tags in working decks are rewritten on the next [Rescan].\nIf merged by mistake, pick the Rev in the revision history and [Split to new ID].',
    '서식만 고친 것을 새 Rev 로':
        'Formatting-only edit as a new Rev',
    "{sid} 을(를) Rev {0} → {1} 로 올립니다.\n\n글꼴·색처럼 서식만 고치면 프로그램이 '고침'으로 알아채지 못합니다. 그럴 때 직접 새 Rev 로 올리는 기능입니다.\n글·그림·배치를 고친 것은 [다시 스캔]이 알아서 올리므로 여기서 할 필요가 없습니다.\n\n어느 것을 새 Rev 로 올릴까요?\n  · 라이브러리 원본: [원본 열기]로 고쳐 저장한 지금의 원본 파일 (저장 {saved})":
        "Raise {sid} from Rev {0} → {1}.\n\nIf only formatting such as font or color is changed, the program does not detect it as an 'edit'. This function raises a new Rev manually in that case.\nChanges to text, pictures or layout are raised automatically by [Rescan], so you do not need to do it here.\n\nWhich should be raised as the new Rev?\n  · Library source file: the current source file you edited and saved with [Open source file] (saved {saved})",
    '\n     ※ 마지막으로 등록한 뒤에 원본 파일이 바뀌지 않았습니다.':
        '\n     ※ The source file has not changed since it was last registered.',
    '  · 고른 덱: {0} 의 {1}번 슬라이드':
        '  · Picked deck: slide {1} of {0}',
    "  · 덱에서 고쳤다면: 취소하고, 사용처 표에서 그 덱(상태 '최신') 한 줄을 고른 뒤 다시 누르세요":
        "  · If you edited it in the deck: cancel, pick that deck's row (state 'Latest') in the where-used table, and click again",
    "\n\n올리고 나면 태그가 있는 다른 덱은 '구버전'으로 나옵니다.\n태그가 없는 덱(교체 대상 폴더 밖)은 구별하지 못해 '최신'으로 보입니다.":
        "\n\nAfter this, other decks with tags show as 'Outdated'.\nDecks without tags (outside the update folders) cannot be told apart and appear as 'Latest'.",
    '라이브러리 원본을 새 Rev 로':
        'Library source file as a new Rev',
    '고른 덱의 슬라이드를 새 Rev 로':
        "Use the chosen deck's slide as new Rev",
    '새 Rev 로 올리는 중… PowerPoint 를 구동합니다':
        'Saving as a new Rev… starting PowerPoint',
    '{sid} 을(를) Rev {0} 로 올렸습니다.\n이 슬라이드를 쓴 덱은 사용처 표에서 골라 최신 슬라이드로 교체할 수 있습니다.':
        'Raised {sid} to Rev {0}.\nDecks that use this slide can be replaced with the latest slide by picking them in the where-used table.',
    '수동 개정 (서식만 고침)':
        'Manual revision (formatting only)',
    '개정 1건':
        'revised: 1,',
    '{sid} 을(를) Rev {0} 로 올렸습니다 ({1} #{index} 의 모습).\n{text}':
        'Raised {sid} to Rev {0} (as it looks in {1} #{index}).\n{text}',
    '나란히 비교':
        'Compare side by side',
    '누르면 크게 봅니다. 크게 본 상태에서 ← → 를 누르면 두 모습이 번갈아 나와 달라진 곳이 잘 보입니다.':
        'Click to enlarge. While enlarged, press ← → to alternate between the two views and see what changed.',
    '◀ 이전':
        '◀ Previous',
    '다음 ▶':
        'Next ▶',
    '달라진 글   (−  왼쪽에만 있는 줄      +  오른쪽에만 있는 줄)':
        'Changed text   (−  lines only on the left      +  lines only on the right)',
    '그림을 만드는 중…\n(PowerPoint 를 잠깐 띄웁니다)':
        'Creating preview…\n(PowerPoint opens briefly)',
    '이 Rev 의 파일이 남아 있지 않아 그림을 보여 줄 수 없습니다.':
        'The file for this Rev no longer exists, so no preview can be shown.',
    '(글을 읽을 수 없어 견주지 못했습니다)':
        '(text could not be read, so no comparison)',
    '글은 같습니다. 그림·배치·서식만 다릅니다.':
        'The text is the same. Only the images, layout and formatting differ.',
    'Rev 순서 바꾸기 — {sid}':
        'Reorder Revs — {sid}',
    '  ◀ 지금 보는 덱의 장':
        '  ◀ slide of the deck being viewed',
    '지금 보고 있는 덱의 장에 든 Rev':
        'Rev in the slide of the deck being viewed',
    '▲ 앞으로':
        '▲ Earlier',
    '▼ 뒤로 (최신 쪽)':
        '▼ Later (latest side)',
    '위가 오래된 것, 맨 아래가 최신입니다. 줄을 골라 ▲▼ 로 옮기세요. 번호는 새 차례대로 r1, r2, … 다시 매겨집니다.':
        'Top is oldest, bottom is latest. Pick a row and move it with ▲▼. Numbers are reassigned in the new order as r1, r2, …',
    '크게 보기':
        'Enlarge',
    '     ·     선명한 그림을 만드는 중…':
        '     ·     Making a sharp preview…',
    '{0}     ·     {1} / {2}{wait}     ·     ← → 앞뒤,  Space·Esc 닫기':
        '{0}     ·     {1} / {2}{wait}     ·     ← → prev/next,  Space·Esc close',
    '그림이 없습니다':
        'No preview',
    '교체 되돌리기':
        'Undo replace',
    '프로그램이 덱을 고칠 때(슬라이드 교체, 태그 기록)마다 고치기 직전의 덱을 덱마다 1개씩 남겨 둡니다. 덱을 골라 그때로 되돌릴 수 있습니다.\n되돌리면 지금의 덱이 새 백업이 되므로, 되돌린 것을 다시 되돌릴 수도 있습니다. 그보다 앞선 상태는 OneDrive 의 버전 기록에서 찾습니다.':
        'Every time the program edits a deck (replacing a slide, writing tags), it keeps one copy per deck from just before the edit. Select a deck to go back to that point.\nReverting makes the current deck the new backup, so you can undo the revert too. For earlier states, look in OneDrive version history.',
    '백업한 때':
        'Backed up at',
    '그때 한 일':
        'What was done then',
    '그 뒤의 덱':
        'Deck since then',
    '고른 덱을 백업으로 되돌리기':
        'Revert selected deck to backup',
    '백업 파일 열어 보기':
        'Open backup file',
    '닫기':
        'Close',
    '파일이 없음':
        'File missing',
    '그 뒤에 또 바뀜':
        'Changed again afterwards',
    '그대로':
        'Unchanged',
    '{0}\n백업: {1}':
        '{0}\nBackup: {1}',
    '되돌릴 덱을 표에서 골라 주세요.':
        'Pick the deck to undo in the table.',
    '{0}\n\n이 덱을 {1:%Y-%m-%d %H:%M} 의 백업으로 되돌립니다. 그때 한 일: {2}\n':
        '{0}\n\nThis reverts the deck to the backup from {1:%Y-%m-%d %H:%M}. What was done then: {2}\n',
    '\n※ 그 뒤에 덱이 또 바뀌었습니다. 되돌리면 그 뒤에 덱에서 고친 것도 함께 사라집니다.\n':
        '\n※ The deck changed again after that. Undoing also discards what was edited in the deck since.\n',
    '\n지금의 덱은 새 백업으로 남습니다. 계속할까요?':
        '\nThe current deck is kept as a new backup. Continue?',
    '{0} 을(를) 되돌렸습니다.':
        '{0} reverted.',
    '작업 기록':
        'Activity log',
    '⌕  작업 · 슬라이드 ID · 덱 이름 · 내용으로 거르기':
        '⌕  Filter by action · slide ID · deck name · content',
    '때':
        'Time',
    '작업':
        'Action',
    '슬라이드':
        'Slide',
    '내용':
        'Details',
    '  (최근 1,000건까지 보여 줍니다. 더 앞의 것은 검색으로 찾으세요)':
        '  (Shows up to the latest 1,000. Use search to find older ones)',
    '기록 {total}건 중 {0}건':
        '{0} of {total} records',
    '고른 덱에 든 라이브러리 슬라이드를 덱의 순서대로 구성안에 담습니다. [PPT 만들기]를 누르면 모두 라이브러리 최신 Rev 로 들어가고, 서식(마스터)은 그 덱의 것을 씁니다. 표지·목차·간지처럼 라이브러리에 없는 장은 빠집니다.':
        "Puts the library slides in the selected deck into the outline, in the deck's order. [Make PPT] then uses the latest Rev of each from the library, with that deck's template (master). Slides not in the library, such as cover, table of contents, and section divider, are left out.",
    '⌕  덱 이름·폴더로 거르기':
        '⌕  Filter by deck name · folder',
    '다른 파일에서…':
        'From another file…',
    '이 덱으로 시작':
        'Start from this deck',
    '{day}    {name}    ·  {0}장 중 {1}장이 라이브러리에 있음':
        '{day}    {name}    ·  {1} of {0} slides are in the library',
    '  ·  최신이 아닌 것 {old}장':
        '  ·  {old} not latest',
    '덱 고르기':
        'Select deck',
    '계보 — {sid}':
        'Lineage — {sid}',
    '{sid} · {0}\nRev 를 왼쪽(처음)부터 오른쪽(최신)으로 놓았습니다. 각 Rev 아래는 지금 그 Rev 가 그대로 들어 있는 덱입니다 (날짜가 늦은 것부터).':
        '{sid} · {0}\nRevs run from left (first) to right (latest). Below each Rev are the decks that currently contain that Rev as is (latest date first).',
    '  (최신)':
        '  (Latest)',
    '처음 나온 날 {0}\n처음 나온 곳 {1}':
        'First seen {0}\nFirst seen in {1}',
    '덱에서 고친 것':
        'Edited in deck',
    '어느 Rev 와도 같지 않습니다. 다음 스캔 때 새 Rev 가 되거나, 충돌이면 현황 탭에서 정합니다.':
        'Matches no Rev. At the next scan it becomes a new Rev, or, if it conflicts, you decide in the Status tab.',
    '누르면 크게 봅니다. ← → 로 Rev 를 차례로 넘깁니다.':
        'Click to enlarge. ← → step through the Revs.',
    '이 Rev 가 든 덱  {0}개':
        'Decks holding this Rev  {0}',
    '{0}곳':
        '{0} places',
    '  (r{rev} 을 고침{0})':
        '  (edited r{rev}{0})',
    ', 충돌':
        ', Conflict',
    '{deck}\n더블클릭 = 덱 열기':
        '{deck}\nDouble-click = open deck',
    '다음 Rev 와 비교 →':
        'Compare with next Rev →',
    '이 Rev 의 파일이 남아 있지 않습니다':
        'The file for this Rev no longer exists',
    '키워드·메모':
        'Keywords · note',
    '고른 {0}장에 키워드를 더합니다. 이미 붙어 있는 키워드와 메모는 그대로 둡니다.':
        'Adds keywords to the {0} selected slides. Existing keywords and notes are kept.',
    '쉼표로 구분합니다.  예) 임원보고, 일정, 26년 계획':
        'Separate with commas.  e.g. Executive report, Schedule, 2026 plan',
    '쓰고 있는 키워드:  ':
        'Keywords in use:  ',
    '아직 없음':
        'None yet',
    '제안 (누르면 더함):':
        'Suggestions (click to add):',
    '확인':
        'OK',
    '더할 키워드':
        'Keywords to add',
    '메모  (언제 쓰는 장표인지, 기준 날짜, 고칠 때 주의할 점 등. 검색에 걸립니다)':
        'Note  (when to use this slide, reference date, things to watch when editing, etc. Searchable)',
    '슬라이드 합치기':
        'Merge slides',
    '고른 슬라이드들을 한 슬라이드의 Rev 들로 합칩니다. 아래 목록의 순서대로 Rev 1, 2, … 가 되고 맨 아래가 최신입니다.\n처음 나온 날짜순으로 놓았습니다. 순서가 다르면 끌어서 옮기거나 [위로]·[아래로]로 고쳐 주세요.':
        'Merges the selected slides into the Revs of one slide. In the list order below they become Rev 1, 2, … and the bottom one is the Latest.\nThey are sorted by first appearance date. If the order is wrong, drag to move them or fix with [Up] / [Down].',
    '남길 ID':
        'ID to keep',
    '나머지 ID 는 없어지고, 그 번호는 다시 쓰지 않습니다':
        'The other IDs are discarded and their numbers are not reused',
    '  (그 슬라이드의 최신)':
        '  (latest of that slide)',
    '   ·   처음 나온 날 {0}\n{1}':
        '   ·   first seen {0}\n{1}',
    '   ·   이 Rev 의 파일은 보관되어 있지 않음':
        '   ·   The file for this Rev is not kept',
    '합치기':
        'Merge',
    '  = 최신':
        '  = Latest',
    '※ 맨 아래(최신)에는 지금 어느 한 슬라이드의 최신인 Rev 를 두어야 합니다.':
        '※ The bottom (latest) must be a Rev that is currently the latest of some slide.',
    '※ 고른 슬라이드가 한 덱에 함께 들어 있는 경우가 있습니다 ({0}개 덱: {1}{2}).\n   서로 다른 장표일 수 있으니 확인해 주세요. 합치면 그 덱에는 같은 슬라이드의 다른 Rev 가 여러 장 있는 것으로 나옵니다.':
        '※ Some selected slides are in the same deck ({0} decks: {1}{2}).\n   They may be different slides, so please check. After merging, that deck will show several Revs of the same slide.',
    '합친 뒤:  {target} 이 Rev 1 ~ {0} 을 갖고, {1} 은(는) 없어집니다. 덱 파일은 건드리지 않습니다. 잘못 합쳤으면 개정 이력에서 Rev 를 골라 [새 ID 로 분리]할 수 있습니다.':
        'After merging:  {target} has Rev 1 ~ {0}, and {1} disappears. Deck files are not touched. If merged by mistake, you can pick a Rev in the revision history and use [Split to new ID].',
    '준비 중…  (전체 {total}개, 예상 약 {0}분)':
        'Preparing…  ({total} in total, about {0} min)',
    'PowerPoint 를 구동하고 있습니다. 진행하는 동안 PowerPoint 를 사용하지 말아 주세요.':
        'Starting PowerPoint. Do not use PowerPoint while this runs.',
    '중단':
        'Stop',
    '곧 끝납니다':
        'Almost done',
    '남은 시간 약 {0}분':
        'About {0} min left',
    '   ·   멈추는 중…':
        '   ·   Stopping…',
    '멈추는 중…':
        'Stopping…',
    '지금 하던 슬라이드까지만 하고 멈춥니다. 나머지는 다음 스캔에서 이어서 합니다.':
        'Stops after the slide in progress. The rest continues at the next scan.',
    '건너뛴 파일':
        'Skipped files',
    "☁ = OneDrive 에만 있고 이 PC 에는 내용이 없는 PPT 입니다. 읽으려면 내려받아야 해서, 몰래 받지 않고 건너뛰었습니다.\n골라서 [이 PC 로 받기]를 누르면 그 PPT 만 '이 장치에 항상 유지'로 바꿉니다 (폴더 안의 다른 파일은 받지 않습니다). OneDrive 가 다 받으면 자동으로 읽습니다.":
        "☁ = PPT only on OneDrive with no content on this PC. Reading needs a download, so it was skipped rather than downloaded without asking.\nSelect them and click [Download to this PC] to switch only those PPT files to 'Always keep on this device' (other files in the folder are not downloaded). They are read automatically when OneDrive finishes.",
    '   — 받는 중':
        '   — downloading',
    '다른 곳에서 열려 있음 (또는 PowerPoint 가 응답하지 않음)':
        'Open elsewhere (or PowerPoint is not responding)',
    '☁ 모두 고르기':
        '☁ Select all',
    '이 PC 로 받기':
        'Download to this PC',
    '고른 {0}개 · {1}':
        '{0} selected · {1}',
    '제외한 슬라이드':
        'Removed slides',
    '최근에 뺀 순':
        'Recently removed',
    '완전히 삭제':
        'Delete permanently',
    '되살리기':
        'Restore',
    '폴더를 뺄 때 자동 제외':
        'Auto-remove when a folder is removed',
    '중복 정리 (같은 내용이 다른 ID 로 있음)':
        'Duplicate cleanup (same content under a different ID)',
    '직접 제외':
        'Removed manually',
    '쓰는 덱이 없어 자동 정리':
        'Auto-cleanup, no deck uses it',
    '제외한 슬라이드 {0}건, 보관 용량 {mb:.0f}MB.  [되살리기] = 라이브러리로 되돌리고 사용처를 다시 스캔.  [완전히 삭제] = 보관 파일을 지워 용량을 비움.  Ctrl·Shift 로 여러 장 선택.  뺐던 스캔 폴더를 다시 넣으면 그 안의 슬라이드를 복구할지 묻습니다':
        '{0} removed slides, archive size {mb:.0f}MB.  [Restore] = return to the library and rescan where used.  [Delete permanently] = delete archived files to free space.  Select several with Ctrl/Shift.  If you add a removed scan folder back, you are asked whether to restore its slides',
    '제외한 슬라이드가 없습니다.':
        'No removed slides.',
    '고른 {0}건 · {1}':
        '{0} selected · {1}',
    '{0}장의 보관 파일을 완전히 지웁니다. 되살릴 수 없습니다.\n이 내용은 앞으로 스캔해도 다시 등록되지 않습니다.\n\n계속할까요?':
        'Permanently deletes the archived files of {0} slides. They cannot be restored.\nThis content will not be registered again by future scans.\n\nContinue?',
    '완전히 삭제: {0}장, {1:.0f}MB 비움':
        'Deleted permanently: {0} slides, {1:.0f}MB freed',
    '스캔 폴더 추가…':
        'Add scan folder…',
    '스캔 폴더 빼기':
        'Remove scan folder',
    '트리에서 맨 위의 스캔 폴더를 고른 뒤 누릅니다':
        'Select a scan folder (top level of the tree), then click',
    '{top}  (찾을 수 없음)':
        '{top}  (not found)',
    "\n상위 폴더 '{0}' 를 체크해서 함께 대상입니다":
        "\nIncluded because parent folder '{0}' is checked",
    '고쳐도 되는 덱 {0}개 / 전체 {total}개':
        '{0} updatable decks / {total} in total',
    '스캔 폴더 선택':
        'Select scan folder',
    '스캔 폴더':
        'Scan folder',
    '라이브러리 폴더와 겹칩니다:\n{0}\n\n라이브러리의 1장짜리 원본 파일을 발표자료로 읽게 되므로, 라이브러리는 발표자료 폴더 밖에 둡니다.':
        "Overlaps the library folder:\n{0}\n\nThe library's single-slide source files would be read as presentations, so keep the library outside the presentation folders.",
    '이미 스캔 폴더 안에 있는 폴더입니다:\n{inside}\n\n그 안의 폴더는 트리에서 체크만 하면 교체 대상이 됩니다.':
        'Already inside a scan folder:\n{inside}\n\nFolders inside it become update folders just by checking them in the tree.',
    "새로 등록하는 슬라이드의 분류(왼쪽 트리의 '분류')를 정하는 규칙입니다. 위의 줄부터 봅니다.\n· 간지 제목: 덱 안의 간지 제목이 이것이면, 그 뒤의 슬라이드는 이 분류\n· 폴더·파일 이름의 낱말: 간지가 없으면, 덱이 든 폴더나 파일 이름에 이 낱말이 들어 있을 때 이 분류\n여러 개는 쉼표로 구분합니다. 규칙을 바꿔도 이미 등록된 슬라이드의 분류는 그대로이고, 새로 등록되는 것부터 적용됩니다. 이미 있는 분류는 [분류 바꾸기]와 트리의 분류 이름 바꾸기로 정리합니다.":
        "Rules that decide the category of newly registered slides ('Category' in the left tree). Rows are checked from the top.\n· Section divider title: if a section divider in the deck has this title, the slides after it get this category\n· Word in folder or file name: if there is no divider, a slide gets this category when the deck's folder or file name contains this word\nSeparate multiple entries with commas. Changing the rules does not change the category of slides already registered; they apply to newly registered ones. Tidy existing categories with [Change category] and by renaming categories in the tree.",
    '간지 제목':
        'Section divider title',
    '폴더·파일 이름의 낱말':
        'Words in folder/file names',
    '추가':
        'Add',
    '빼기':
        'Remove',
    '위로':
        'Up',
    '아래로':
        'Down',
    '어디에도 맞지 않으면':
        'If nothing matches',
    ' 자':
        ' chars',
    '표지로 볼 첫 장: 글자 수가 이보다 적으면':
        'First slide counts as a cover if its text is shorter than this',
    '목차로 볼 제목 (쉼표로 구분)':
        'Titles counted as table of contents (comma-separated)',
    '폴더 이름 앞의 YY_MMDD (예: 26_0921 회의)를 덱의 날짜로 씁니다. 없으면 파일 수정일을 씁니다':
        "Use the YY_MMDD at the start of the folder name (e.g. 26_0921 meeting) as the deck's date. If there is none, the file's modified date is used",
    '덱의 날짜':
        'Deck date',
    '동영상·오디오가 든 장은 등록하지 않습니다 (크고, 고쳐 쓰는 일이 거의 없습니다)':
        'Slides with video or audio are not registered (they are large and rarely edited)',
    "덱 보기에는 회색 칸 '동영상'으로 보이고, 다른 덱에 넣을 때는 [열린 덱에 넣기 → 이 덱에 든 모습 그대로]로 덱 파일에서 바로 복사합니다.\n이미 등록된 동영상 슬라이드는 '할 일' 줄의 안내로 한 번에 뺄 수 있습니다.":
        "In deck view they show as a gray 'video' cell, and when inserting into another deck, [Insert into open deck → As it is in this deck] copies them straight from the deck file.\nAlready registered video slides can be removed at once from the 'To do' bar notice.",
    '동영상·오디오':
        'Video/audio',
    '제한 없음':
        'No limit',
    '한 장(슬라이드 + 그 장의 그림·미디어)이 이보다 크면 등록하지 않습니다. 고해상도 사진이 많이 든 장을 거를 때 씁니다.':
        'A slide (slide + its pictures and media) larger than this is not registered. Use it to filter out slides with many high-resolution photos.',
    '한 장의 크기가 이보다 크면 등록하지 않음':
        'Do not register a slide larger than this',
    '덱 안에서 복제해 고친 장은 별개의 새 슬라이드로 등록합니다 (원본의 새 Rev·충돌로 보지 않음)':
        'Slides duplicated and edited inside a deck are registered as separate new slides (not treated as a new Rev or conflict of the original)',
    'PowerPoint 에서 슬라이드를 복제하면 숨은 태그(ID·Rev)도 복제됩니다. 한 덱에 같은 ID 의 장이 여럿이면\n먼저 만들어진 장을 원본으로 보고(고쳤으면 새 Rev), 나머지 가운데 내용이 달라진 장은 새 ID 로 등록합니다.\n끄면 전처럼 태그를 믿습니다 (복제본이 원본의 새 Rev 가 되거나 충돌로 나옵니다).':
        'Duplicating a slide in PowerPoint also duplicates its hidden tag (ID, Rev). If one deck has several slides with the same ID,\nthe one created first is treated as the original (a new Rev if edited), and the others whose content differs are registered with a new ID.\nWhen off, tags are trusted as before (a duplicate becomes a new Rev of the original or shows as a conflict).',
    '복제한 장':
        'Duplicated slides',
    "표지·목차·간지·빈 슬라이드는 덱마다 고쳐 쓰는 것이라 등록하지 않습니다. 덱의 날짜는 Rev 의 순서와 '최근에 쓴 순' 정렬, 라이브러리 보관 기한(마지막으로 쓰인 날)에 씁니다.":
        "Cover, table of contents, section divider, and blank slides are edited per deck, so they are not registered. The deck date is used for Rev order, 'Recently used' sorting, and the library retention period (the date last used).",
    "분류 {0}개 + 어디에도 맞지 않으면 '{1}'   ·   슬라이드 ID 는 프로그램이 {2} 처럼 자동으로 붙입니다":
        "{0} categories + '{1}' if nothing fits   ·   Slide IDs are assigned automatically by the program, like {2}",
    '어디에도 맞지 않을 때의 분류를 적어 주세요.':
        'Enter the category to use when nothing else fits.',
    '설정':
        'Settings',
    '라이브러리 폴더:  {0}':
        'Library folder:  {0}',
    '옮기기…':
        'Move…',
    '라이브러리 폴더(원본·썸네일·대장·백업·제외 보관)를 통째로 다른 곳으로 옮깁니다.\n이 창에서 바꾼 다른 설정은 저장하지 않고 닫습니다.':
        'Moves the whole library folder (source files, thumbnails, index, backups, removed-slide archive) elsewhere.\nOther settings changed in this window are closed without saving.',
    '폴더':
        'Folders',
    '분류·등록 규칙':
        'Category and registration rules',
    '용량·보관':
        'Storage and retention',
    '확인을 누르면 저장하고 다시 스캔합니다. 태그를 적거나 등록할 것이 있으면 무엇을 할지 먼저 보여 줍니다.':
        'OK saves and rescans. If there are tags to write or slides to register, it shows what it will do first.',
    '스캔 폴더를 하나 이상 지정해 주세요.':
        'Specify at least one scan folder.',
    '찾을 수 없는 폴더입니다:\n':
        'Folder not found:\n',
    '라이브러리 폴더에는 현재본(등록된 슬라이드 파일), 이전 Rev 파일, 썸네일, 덱 백업, 제외한 슬라이드의 보관분이 들어 있습니다.\n전체가 한도를 넘으면 ① 보관 기한이 지난 것을 지우고(오래 안 쓴 슬라이드는 제외 보관으로) ② 그래도 넘으면 덱 백업·제외 보관을 오래된 것부터 지우고 ③ 그래도 넘으면 오래 안 쓴 슬라이드부터 ID 단위로 뺍니다 (켤 때와 스캔 뒤에 자동).\n오래 안 쓴 슬라이드는 ID 단위(현재본·이전 Rev·썸네일 함께)로 빠지고, 뺀 슬라이드는 그 뒤의 새 덱에 나타나면 다시 등록됩니다. 대장은 지우지 않습니다.\n이와 따로, 어느 덱에도 들어 있지 않은 Rev 는 스캔할 때 Rev 단위로 제외 보관에 옮깁니다 (맨 아래 체크).':
        'The library folder holds current files (registered slide files), previous Rev files, thumbnails, deck backups, and the removed-slide archive.\nWhen the total exceeds the limit: 1) delete what is past its retention period (long-unused slides go to the removed-slide archive), 2) if still over, delete deck backups and the removed-slide archive, oldest first, 3) if still over, remove long-unused slides by ID (automatic at startup and after a scan).\nLong-unused slides are removed by ID (current files, previous Revs, and thumbnails together), and a removed slide is registered again if it appears in a new deck afterwards. The index is never deleted.\nSeparately, a Rev that is in no deck is moved to the removed-slide archive per Rev at scan time (bottom checkbox).',
    '항목':
        'Item',
    '크기':
        'Size',
    '파일 수':
        'File count',
    '설명':
        'Description',
    '한도 없음':
        'No limit',
    '라이브러리 폴더 전체의 한도. 넘으면 보관분을 지워 맞춥니다. 기본 10GB':
        'Limit for the whole library folder. If exceeded, archived items are deleted to fit. Default 10GB',
    '라이브러리 한도':
        'Library limit',
    '라이브러리 보관 (마지막으로 쓰인 날부터)':
        'Library retention (from last used date)',
    "그 ID 의 어느 Rev 든 든 덱 중 가장 최근 덱의 날짜가 '마지막으로 쓰인 날'입니다. 이 날이 지난 슬라이드는 ID 단위로 (현재본·이전 Rev·썸네일 함께) 제외 보관으로 옮기고, 아래 제외 보관 기한이 지나면 완전히 지웁니다.\n뺀 뒤의 새 덱에 그 장이 다시 나타나면 다시 등록됩니다. 기본 365일":
        "The date of the most recent deck containing any Rev of that ID is its 'last used date'. Slides past this date are moved, per ID (current files, older Revs and thumbnails together), to the removed-slide archive, and deleted permanently after the removed-slide retention period below.\nIf the slide appears again in a new deck after removal, it is registered again. Default 365 days",
    '덱 백업 보관':
        'Deck backups retention',
    '교체·태그 기록 직전의 덱 사본. 그 전 상태는 OneDrive 의 버전 기록에도 남습니다. 기본 180일':
        'Copy of the deck just before a replace or tag write. The earlier state also remains in OneDrive version history. Default 180 days',
    '제외한 슬라이드 보관':
        'Removed slides retention',
    '제외한 슬라이드의 파일. 지나면 완전히 지워져 되살릴 수 없습니다 (제외한 기록은 남음). 기본 180일':
        'Files of removed slides. After this they are deleted permanently and cannot be restored (the removal records stay). Default 180 days',
    ' 일':
        ' days',
    '기한 없음':
        'No expiry',
    '용량에 여유가 있어도 보관 기한이 지난 것은 지운다':
        'Delete items past the retention period even if there is room',
    '끄면(기본) 기한은 한도를 넘었을 때 먼저 지울 기준으로만 씁니다. 켜면 한도와 상관없이 기한이 지나면 지웁니다.':
        'When off (default), the retention period is only used to decide what to delete first once the limit is exceeded. When on, anything past the retention period is deleted regardless of the limit.',
    '한도를 맞추기 위해 오래 안 쓴 슬라이드를 뺄 때 묻지 않는다':
        "Don't ask before removing least-recently-used slides to fit the limit",
    "끄면(기본) 보관분을 다 지워도 한도를 넘을 때 '할 일' 줄에 어떤 슬라이드를 빼면 맞는지 알리고, 목록을 보고 확인한 뒤 뺍니다.":
        "When off (default), if the limit is still exceeded after deleting all retained items, the 'To do' bar tells you which slides to remove to fit, and they are removed after you check the list.",
    '쓰는 덱이 없는 Rev 는 스캔할 때 제외 보관으로 옮긴다':
        'Move Revs not used by any deck to the removed-slide archive on scan',
    '덱이 지워졌거나 덱의 장이 다른 Rev 로 바뀌어 어느 덱에도 들어 있지 않은 Rev 를 스캔할 때 자동으로 뺍니다 (기본 켬).\n최신 Rev 도 쓰는 덱이 없으면 빼고, 덱이 쓰는 앞 Rev 가 다시 최신이 됩니다. 스캔 확인 창에 몇 개인지 먼저 보입니다.\n빼지 않는 것: 어느 덱에도 없는 슬라이드의 최신 Rev(위의 라이브러리 보관 기한을 따름), 라이브러리 원본을 직접 고쳐 올린 최신 Rev,\n읽지 못한 덱(OneDrive 에만 있는 PPT 등)에 들어 있던 Rev.\n뺀 Rev 는 [제외한 슬라이드…]에서 되살릴 수 있고(별개 슬라이드로 돌아옴), 제외 보관 기한이 지나면 완전히 지워집니다.':
        'On scan, automatically removes Revs that are in no deck, because the deck was deleted or its slide was changed to another Rev (on by default).\nIf the latest Rev is also in no deck, it is removed too, and the previous Rev used by a deck becomes the latest again. The scan confirmation window shows the count first.\nNot removed: the latest Rev of a slide that is in no deck (follows the library retention period above), a latest Rev made by editing the library source file directly,\nand Revs that were in a deck that could not be read (such as a PPT that exists only on OneDrive).\nRemoved Revs can be restored from [Removed slides…] (they come back as separate slides) and are deleted permanently after the removed-slide retention period.',
    '지금 정리':
        'Clean up now',
    '위의 보관 기한으로 기한 지난 것을 지우고, 한도를 넘으면 오래된 것부터 더 지웁니다 (설정을 저장하지 않아도 됩니다). 무엇을 지울지 먼저 보여 줍니다.':
        'Deletes items past the retention period above, and if the limit is still exceeded, deletes the oldest ones too (no need to save settings first). Shows what will be deleted first.',
    "등록된 슬라이드의 최신 파일. 줄이려면 목록을 '용량 큰 순'으로 놓고 안 쓰는 것을 제외":
        "Latest files of registered slides. To reduce, sort the list by 'Largest size' and remove the ones you don't use",
    '최신이 아닌 Rev 의 파일 (slides\\_history)':
        'Files of Revs that are not the latest (slides\\_history)',
    '목록의 그림 (다시 만들 수 있음)':
        'Previews shown in the list (can be regenerated)',
    '덱을 고치기 직전의 사본 (_backup)':
        'Copies of decks made just before editing (_backup)',
    '제외한 슬라이드의 파일 (_removed). [제외한 슬라이드…]에서 되살리거나 완전 삭제':
        'Files of removed slides (_removed). Restore or delete permanently in [Removed slides…]',
    '데이터베이스·설정 (_index)':
        'Database and settings (_index)',
    '전체':
        'Total',
    '전체 {0:.2f}GB':
        'Total {0:.2f}GB',
    ' — 초과':
        ' — over',
    ' / 한도 {limit:g}GB':
        ' / limit {limit:g}GB',
    '지울 보관분이 없습니다.':
        'Nothing archived to delete.',
    "\n보관분을 다 지워도 한도를 넘습니다 ({0:.2f}GB). 오래 안 쓴 슬라이드를 빼는 안내가 '할 일' 줄에 나옵니다.":
        "\nEven if all retained files are deleted, it exceeds the limit ({0:.2f}GB). Tips for removing long-unused slides appear in the 'To do' bar.",
    '보관분 {0} 을 지웁니다.\n{text}\n\n제외 보관은 완전히 지워져 되살릴 수 없습니다(제외한 기록은 남음). 오래 안 쓴 슬라이드는 제외 보관으로 옮깁니다. 뺀 슬라이드는 그 뒤의 새 덱에 나타나면 다시 등록됩니다. 계속할까요?':
        'Deletes {0} of archive.\n{text}\n\nThe removed-slide archive is deleted permanently and cannot be restored (the removal records remain). Long-unused slides are moved to the removed-slide archive. Removed slides are registered again if they appear in a new deck afterwards. Continue?',
    "\n\n※ 다 지워도 한도를 넘습니다. 끝난 뒤 '할 일' 줄에서 오래 안 쓴 슬라이드를 빼세요.":
        "\n\n※ Even deleting everything stays over the limit. Afterwards, remove long-unused slides from the 'To do' bar.",
    '정리하는 중…':
        'Cleaning up…',
    '정리하지 못했습니다.':
        'Could not clean up.',
    '스캔 폴더 아래의 PPT 를 모두 읽어 사용처를 찾습니다. 읽기만 합니다.\n☑ 체크한 폴더의 덱은 고쳐도 되는 곳(교체 대상)입니다. 스캔할 때 태그를 적고, [구버전 최신화]가 구버전 슬라이드를 바꿉니다. 고치기 전에 백업합니다.\n상위 폴더를 체크하면 그 아래 폴더(앞으로 생길 폴더 포함)도 모두 대상입니다. PPT 가 든 폴더만 보입니다.':
        'Reads every PPT under the scan folders to find where used. Read-only.\n☑ Decks in checked folders may be edited (update folders). Scanning writes tags, and [Update outdated] replaces outdated slides. Decks are backed up before any edit.\nChecking a parent folder includes all folders under it, including ones created later. Only folders containing PPT files are shown.',
    'SlideLib 시작하기':
        'Get started with SlideLib',
    '< 이전':
        '< Back',
    '다음 >':
        'Next >',
    '시작':
        'Start',
    '1 / 4  라이브러리 폴더':
        '1 / 4  Library folder',
    '슬라이드마다 만드는 1장짜리 원본 파일, 썸네일, 대장(사용처 기록)을 둘 폴더입니다.':
        'The folder that will hold the one-slide source files made for each slide, thumbnails, and the index (where-used records).',
    '새 빈 폴더를 권합니다. 다음 쪽에서 고를 발표자료 폴더 안에 두면 안 됩니다.\n예전에 쓰던 라이브러리 폴더를 고르면 그 슬라이드와 기록을 그대로 이어서 씁니다.':
        'A new empty folder is recommended. Do not put it inside a presentation folder you choose on the next page.\nIf you pick a library folder you used before, its slides and records carry on as they are.',
    'SlideLib 라이브러리':
        'SlideLib library',
    '찾아보기…':
        'Browse…',
    '라이브러리 폴더':
        'Library folder',
    '예전에 쓰던 라이브러리입니다. 그대로 이어서 씁니다.':
        'This is a library you used before. It carries on as it is.',
    '비어 있지 않은 폴더입니다. 그 안에 slides, thumbs, _index 폴더를 만들어 씁니다.':
        'This folder is not empty. The slides, thumbs and _index folders will be created and used inside it.',
    '빈 폴더입니다.':
        'Empty folder.',
    '아직 없는 폴더입니다. [시작]을 누를 때 만듭니다.':
        'This folder does not exist yet. It is created when you click [Start].',
    'C:\\… 처럼 전체 경로로 적어 주세요.':
        'Enter a full path such as C:\\…',
    '만들 수 없는 위치입니다. 있는 폴더를 고르거나, 있는 폴더 바로 아래의 새 폴더로 적어 주세요.':
        'This location cannot be created. Pick an existing folder, or enter a new folder directly under an existing one.',
    '발표자료 폴더(스캔 폴더)와 겹칩니다:\n{scan}\n\n라이브러리는 발표자료 폴더 밖에 둡니다.':
        'Overlaps a presentation folder (scan folder):\n{scan}\n\nKeep the library outside the presentation folders.',
    '2 / 4  발표자료 폴더':
        '2 / 4  Presentation folders',
    'PPT 가 있는 폴더를 추가하세요. 하위 폴더까지 모두 읽습니다.':
        'Add the folders that contain your PPT files. All subfolders are read too.',
    '\n지금 작업 중인 덱이 있는 폴더만 체크하고, 지난 자료는 읽기만 하도록 두는 것을 권합니다. 나중에 바꿀 수 있습니다.':
        '\nWe recommend checking only the folders with decks you are working on now and leaving past material read-only. You can change this later.',
    '3 / 4  분류 규칙':
        '3 / 4  Category rules',
    '슬라이드를 처음 등록할 때 붙일 분류를 정합니다. 기본값 그대로 두어도 되고, 나중에 [설정]에서 바꾸거나 슬라이드마다 [분류 바꾸기]로 고칠 수 있습니다.':
        'Sets the category given to slides when they are first registered. You can keep the defaults, change them later in [Settings], or fix them per slide with [Change category].',
    '분류 규칙':
        'Category rules',
    '4 / 4  준비 끝':
        '4 / 4  Ready',
    '[시작]을 누르면 설정을 저장하고 프로그램을 켭니다.':
        'Press [Start] to save the settings and launch the app.',
    "라이브러리:  {0}\n발표자료 폴더 {1}개 (PPT {decks}개), 교체 대상 {2}곳 (덱 {target}개)\n분류:  {3}  (어디에도 맞지 않으면 {4})\n슬라이드 ID:  프로그램이 {5} 처럼 자동으로 붙입니다\n\n켜진 뒤 몇 초 안에 위쪽 '할 일' 줄에 '⟳ 스캔하면: 등록 n건 (약 n분)'이 나옵니다. 누르면 무엇을 할지 먼저 보여 주고 확인을 받습니다.\n\n등록은 PowerPoint 로 슬라이드마다 1장짜리 원본 파일을 만드는 일이라, 수백 장이면 30분 넘게 걸립니다. 그동안 PowerPoint 를 쓰지 마세요. 중간에 멈춰도 다음 스캔에서 이어서 합니다.":
        "Library:  {0}\n{1} presentation folders ({decks} PPT files), {2} update folders ({target} decks)\nCategories:  {3}  ({4} if nothing fits)\nSlide ID:  assigned automatically by the program, like {5}\n\nWithin a few seconds of starting, '⟳ On scan: n registrations/revisions (about n min)' appears in the 'To do' bar at the top. Clicking it first shows what will be done and asks for confirmation.\n\nRegistering means creating a one-slide source file for each slide with PowerPoint, so hundreds of slides take over 30 minutes. Do not use PowerPoint meanwhile. If it stops midway, the next scan picks up where it left off.",
    '설정을 저장하지 못했습니다.\n{0}\n\n{e}':
        'Could not save settings.\n{0}\n\n{e}',
    '이 PC ({0}, {1})':
        'This PC ({0}, {1})',
    "다른 PC '{0}' ({1} 에 켬. 그 뒤 꺼졌는데 잠금이 남았을 수도 있습니다)":
        "Another PC '{0}' (started {1}. It may have shut down since, leaving the lock behind)",
    '같은 라이브러리를 쓰는 SlideLib 이 이미 켜져 있습니다: {where}\n\n둘을 함께 쓰면 스캔이 두 번 실행되어, 같은 슬라이드가 서로 다른 ID 로 두 번 등록될 수 있습니다.\n먼저 켜 둔 창을 쓰는 것을 권합니다.\n\n그래도 켤까요?':
        'Another SlideLib using the same library is already running: {where}\n\nUsing both can run the scan twice, so the same slide may be registered twice under different IDs.\nUsing the window that was opened first is recommended.\n\nOpen anyway?',
    '시작하지 못했습니다.\n\n':
        'Could not start.\n\n',
    '라이브러리 파일이 없습니다: {missing}':
        'Library file missing: {missing}',
    '구성안에 슬라이드가 없습니다.':
        'The outline has no slides.',
    '출력 파일이 PowerPoint 에서 열려 있습니다. 닫고 다시 실행해 주세요.':
        'The output file is open in PowerPoint. Close it and run again.',
    '만든 덱의 슬라이드 구성이 구성안과 다릅니다: {got}':
        'The slides in the built deck differ from the outline: {got}',
    '슬라이드 목록':
        'Slide list',
    '현재 Rev':
        'Current Rev',
    '사용 횟수':
        'Uses',
    '구버전 사용 횟수':
        'Outdated uses',
    '그중 교체 대상 덱':
        'Of those, updatable decks',
    '라이브러리 파일':
        'Library file',
    '덱에 든 Rev':
        'Rev in deck',
    '판별 근거':
        'Match basis',
    '전체 경로':
        'Full path',
    '처음 나온 날짜':
        'First seen',
    '출처 덱':
        'Source deck',
    '보관 파일':
        'Archived file',
    'PowerPoint 가 실행 중이 아닙니다. 덱을 PowerPoint 에서 먼저 열어 주세요.':
        'PowerPoint is not running. Open the deck in PowerPoint first.',
    'PowerPoint 가 지금 응답하지 않습니다. 대화 상자가 떠 있으면 닫은 뒤 다시 해 주세요.\n({0})':
        'PowerPoint is not responding right now. If a dialog is open, close it and try again.\n({0})',
    'PowerPoint 의 맨 앞 창이 제한된 보기입니다. 그 창에서 [편집 사용]을 누르거나 창을 닫은 뒤 다시 해 주세요.':
        'The front PowerPoint window is in Protected View. Click [Enable Editing] in that window or close it, then try again.',
    'PowerPoint 에 열려 있는 덱이 없습니다. 덱을 먼저 열어 주세요.':
        'No deck is open in PowerPoint. Open a deck first.',
    'PowerPoint 에서 덱의 창을 찾지 못했습니다. 덱의 창을 한 번 클릭한 뒤 다시 해 주세요.':
        "Could not find the deck's window in PowerPoint. Click the deck's window once and try again.",
    '슬라이드 쇼가 진행 중입니다. 쇼를 끝낸 뒤 다시 해 주세요.':
        'A slide show is running. End the show and try again.',
    '지금 보고 있는 것은 라이브러리 원본({0})입니다. 넣을 덱의 창을 한 번 클릭한 뒤 다시 해 주세요.':
        'The window in front is the library source file ({0}). Click the window of the deck to insert into once and try again.',
    'PowerPoint 가 지금 응답하지 않습니다.':
        'PowerPoint is not responding right now.',
    '라이브러리 파일이 없습니다: ':
        'Library file missing: ',
    '{sid} 를 넣지 못했습니다.':
        'Could not insert {sid}.',
    '\n{done}장은 이미 들어갔습니다. PowerPoint 에서 확인해 주세요.':
        '\n{done} slides were already inserted. Check in PowerPoint.',
    '덱 파일이 없습니다: {deck}':
        'Deck file missing: {deck}',
    '덱에 없는 번호입니다: {bad} (덱은 {total_src}장). [다시 스캔] 뒤에 다시 해 주세요.':
        'Not a slide number in the deck: {bad} (the deck has {total_src} slides). [Rescan] and try again.',
    '#{i} 를 넣지 못했습니다.':
        'Could not insert #{i}.',
    '#{0} ← {1} #{i} (덱에 든 모습 그대로)':
        '#{0} ← {1} #{i} (as it is in this deck)',
    'PowerPoint 에서 슬라이드를 먼저 골라 주세요.':
        'Select a slide in PowerPoint first.',
    '모델 받기를 멈췄습니다.':
        'Model download stopped.',
    '받은 파일이 올바르지 않습니다: {name}':
        'The downloaded file is not valid: {name}',
    '바로 뒤 {0}번':
        'next {0}×',
    '같은 덱 {0}곳':
        'same deck {0}×',
    '주제 {0}%':
        'topic {0}%',
    '같은 장표 +{0}':
        'same slide +{0}',
    '내용 {0}%':
        'content {0}%',
    'numpy 가 없습니다.':
        'numpy is not installed.',
    '\n받았습니다:':
        '\nDownloaded:',
    '슬라이드 {0} · 색인 {1:.1f}초 · 벡터 없는 것 {2} · 모델 {3} · 실행 도구 {4}':
        'slides {0} · indexing {1:.1f}s · without vectors {2} · model {3} · runtime {4}',
    '있음':
        'present',
    '\n벡터 {n}개 · {0:.0f}초':
        '\n{n} vectors · {0:.0f}s',
    '  기준과 같은 장표:':
        '  Same slide as the reference:',
    '역할 제안':
        'Role suggestions',
    '폴더를 찾을 수 없음':
        'Folder not found',
    '지금은 읽을 수 없어 지난 스캔 결과를 사용함 ({error})':
        'Could not read now, so the result of the previous scan is used ({error})',
    '대장의 Rev 정보를 읽지 못했습니다. 스캔을 멈춥니다. (slides 는 있는데 revisions 가 비어 있음)':
        'Could not read Rev information from the index. Stopping the scan. (slides exist but revisions is empty)',
    '라이브러리 원본도 고쳐져 있습니다. 원본이 새 Rev 가 됩니다':
        'The library source file was also edited. The source file becomes the new Rev',
    '같은 Rev 를 다른 덱에서도 다르게 고쳤습니다':
        'The same Rev was edited differently in other decks too',
    '구버전(r%d)을 고쳤습니다. 최신은 r%d':
        'Edited outdated (r%d). Latest is r%d',
    '스캔: 덱 {0}개, 슬라이드 {1}장':
        'Scan: {0} decks, {1} slides',
    '없어진 PPT 파일 {0}개에서만 쓰이던 슬라이드 {1}건을 라이브러리에서 완전히 삭제합니다':
        'Permanently deleting {1} slides used only in the {0} missing PPT files from the library',
    '스캔 폴더를 뺄 때 제외했던 슬라이드 {0}건이 다시 스캔 범위에 들어와 되살립니다 (원래 ID 그대로)':
        '{0} slides removed when a scan folder was removed are back in scan range and will be restored (original IDs kept)',
    '새로 등록할 슬라이드 {0}건':
        '{0} slides to newly register',
    ' (이전 Rev 포함 파일 {n}개)':
        ' ({n} files including previous Revs)',
    '   그중 덱 안에서 복제해 고친 장 {0}장 → 원본의 개정·충돌이 아니라 별개의 새 슬라이드로 등록':
        '   Of these, {0} slides duplicated and edited within a deck → registered as separate new slides, not as revisions or conflicts of the original',
    '      {0} #{1}  ({2} 을 복제)':
        '      {0} #{1}  (duplicate of {2})',
    '기존 슬라이드의 새 Rev {0}건 (태그 없는 덱에서 찾음)':
        '{0} new Revs of existing slides (found in decks without tags)',
    '라이브러리 원본을 직접 고친 슬라이드 {0}건 → 새 Rev':
        '{0} slides whose library source file was edited directly → new Rev',
    '덱에서 고친 슬라이드 {0}건 → 새 Rev':
        '{0} slides edited in deck → new Rev',
    ' (덮어씀)':
        ' (overwritten)',
    '태그를 적을 작업 덱 {0}개 (슬라이드 {1}장, 덱은 먼저 백업)':
        '{0} working decks to write tags to ({1} slides, decks are backed up first)',
    '쓰는 덱이 없는 Rev 약 {0}개 → 제외 보관으로 옮김 ([제외한 슬라이드…]에서 되살릴 수 있음)':
        'About {0} Revs not used by any deck → moved to the removed-slide archive (can be restored from [Removed slides…])',
    '쓰는 덱이 없는 Rev 가 {0}개인데, 덱이 쓰는 슬라이드가 절반도 안 되어 자동으로 정리하지 않습니다 (덱을 제대로 읽지 못했을 수 있습니다)':
        '{0} Revs are not used by any deck, but fewer than half of the slides are used by decks, so they are not cleaned up automatically (decks may not have been read correctly)',
    "자동으로 정할 수 없는 것 {0}건 (현황 탭에서 '충돌'로 표시)":
        "{0} items cannot be decided automatically (shown as 'Conflict' in the Status tab)",
    'PowerPoint 에 열려 있는 덱 (닫지 않아도 됩니다. 지금 화면의 내용으로 읽고, 태그는 열린 문서에 적습니다 — 저장은 PowerPoint 가 합니다): ':
        'Decks open in PowerPoint (no need to close them. They are read as currently shown, and tags are written to the open document — PowerPoint saves): ',
    '다른 곳에서 열려 있어 이번에는 건너뛰는 덱: ':
        'Decks open elsewhere, skipped this time: ',
    '예상 시간: 약 {0}분 (원본 파일 {1}개 변환, 10장에 약 1분)':
        'Estimated time: about {0} min (converting {1} source files, about 1 min per 10 slides)',
    '새로 등록하거나 고칠 것이 없습니다.':
        'Nothing to newly register or revise.',
    'PowerPoint 가 이 덱의 수정을 막고 있습니다 (편집이 제한된 글꼴이나 보호 설정)':
        'PowerPoint is blocking edits to this deck (fonts with restricted editing, or protection settings)',
    '저장한 덱을 읽을 수 없음':
        'Cannot read the saved deck',
    '{0}번: 태그가 계획과 다름':
        '#{0}: tag differs from the plan',
    '열린 문서에 태그를 적지 못했습니다 (다음 스캔에서 다시 적습니다): ':
        'Could not write tags to the open document (will retry at the next scan): ',
    '{n}장, PowerPoint 에 열린 문서에 기록 (저장은 PowerPoint 가)':
        '{n} slides, written to the document open in PowerPoint (PowerPoint saves)',
    '다른 곳에서 열려 있어 태그를 적지 못함':
        'Could not write tags because the deck is open elsewhere',
    '스캔하는 사이에 덱이 바뀌어 태그를 적지 않음':
        'Deck changed during the scan, so tags were not written',
    ', PowerPoint 가 수정을 막는 덱이라 파일에 직접 기록':
        ', written directly to the file because PowerPoint blocks edits to this deck',
    '태그를 적지 않았습니다. 덱은 그대로입니다: {err}':
        'Tags not written. The deck is unchanged: {err}',
    '{0}장, 백업 {bak}{direct}':
        '{0} slides, backup {bak}{direct}',
    '태그를 적지 못했습니다. 덱은 그대로입니다: ':
        'Could not write tags. The deck is unchanged: ',
    '태그 기록: {0}':
        'Tags written: {0}',
    '원본 파일을 직접 수정':
        'Source file edited directly',
    '라이브러리 원본 반영: {sid}':
        'Applying library source file: {sid}',
    '스캔 시 자동 등록':
        'Auto-register on scan',
    '스캔 시 자동 개정 (태그 없는 덱)':
        'Auto-revise on scan (decks without tags)',
    '덱에서 수정':
        'Edited in deck',
    '뽑은 내용이 스캔한 것과 다름':
        'Extracted content differs from what was scanned',
    '새로 등록 {0}건, 개정 {1}건, 태그를 적은 덱 {2}개':
        'Newly registered: {0}, revised: {1}, decks tagged: {2}',
    ', 되살림 {0}건':
        ', {0} restored',
    ', 없어진 파일의 슬라이드 완전 삭제 {0}건':
        ', {0} slides of missing files permanently deleted',
    ', 라이브러리 원본 수정 반영 {0}건':
        ', {0} library source file edits applied',
    '쓰는 덱이 없는 Rev {0}개를 제외 보관으로 옮겼습니다 ([제외한 슬라이드…]에서 되살릴 수 있습니다)':
        'Moved {0} Revs not used by any deck to the removed-slide archive (can be restored from [Removed slides…])',
    '중간에 멈췄습니다. 나머지는 다음 스캔에서 이어서 합니다.':
        'Stopped midway. The rest continues at the next scan.',
    '실패 {0}건 (다음 스캔에서 다시 시도)':
        '{0} failed (will retry at the next scan)',
    '   {n}건: {text}':
        '   {n}: {text}',
    '읽지 못한 파일 (다음 스캔에서 다시 읽습니다):':
        'Files that could not be read (will be read again at the next scan):',
    'OneDrive 에만 있어 읽지 않은 PPT {cloud}개 (왼쪽 트리의 ☁ 에서 이 PC 로 받으면 읽습니다)':
        '{cloud} PPT files only in OneDrive were not read (download them to this PC from ☁ in the left tree and they will be read)',
    '이 슬라이드는 지금 충돌 상태가 아닙니다. 다시 스캔해 주세요.':
        'This slide is no longer in conflict. Rescan and try again.',
    '{sid} 에 Rev {rev} 가 없습니다.':
        '{sid} has no Rev {rev}.',
    '이 Rev 의 파일이 보관되어 있지 않아 분리할 수 없습니다.':
        'The file for this Rev is not retained, so it cannot be split.',
    '앞 Rev(r{prev})의 파일이 보관되어 있지 않아 최신 Rev 를 떼어 낼 수 없습니다.':
        'The file for the previous Rev (r{prev}) is not retained, so the latest Rev cannot be detached.',
    '{sid} r{rev} 에서 분리':
        'Split from {sid} r{rev}',
    '{sid} r{rev} 만 뺌':
        'Only {sid} r{rev} removed',
    '{sid} 의 r{rev} 를 {new} 로 떼어 냈지만 제외하지는 못했습니다. 목록에서 {new} 를 골라 [라이브러리에서 제외]해 주세요.':
        'Detached r{rev} of {sid} as {new}, but could not remove it. Select {new} in the list and use [Remove from library].',
    '[{sid} r{rev} 만 제외] ':
        '[Only {sid} r{rev} removed] ',
    '정리하지 못했습니다: ':
        'Could not clean up: ',
    'Rev 정리: {sid} r{rev}':
        'Rev cleanup: {sid} r{rev}',
    '{sid} r{rev} · 쓰는 덱이 없음':
        '{sid} r{rev} · not used by any deck',
    '[{sid} r{rev} 자동 정리] ':
        '[{sid} r{rev} auto cleanup] ',
    '떼어 냈지만 제외하지 못했습니다 (파일이 열려 있음). 목록에서 골라 제외해 주세요':
        'Detached but could not be removed (file is open). Select it in the list and remove it',
    '{0}: 슬라이드 태그가 없는 파일입니다':
        '{0}: file has no slide tags',
    '합칠 슬라이드를 둘 이상 고르고, 그중 하나를 남길 ID 로 정해 주세요.':
        'Select two or more slides to merge and choose one of them as the ID to keep.',
    '그 사이에 대장이 바뀌었습니다. 창을 닫고 다시 해 주세요.':
        'The index changed in the meantime. Close the window and try again.',
    '라이브러리 원본을 고친 뒤 아직 반영하지 않은 슬라이드가 있습니다: {0}\n먼저 [다시 스캔]해 주세요.':
        'Slides whose library source file was edited are not applied yet: {0}\n[Rescan] first.',
    '맨 아래(최신)에는 합치기 전 어느 한 슬라이드의 최신 Rev 를 두어야 합니다.':
        'The bottom (latest) must hold the latest Rev of one of the slides before merging.',
    '{0} 이 PowerPoint 에서 열려 있습니다. 닫고 다시 해 주세요.':
        '{0} is open in PowerPoint. Close it and try again.',
    '{sid} (Rev {0}) 를 {target} 에 합침':
        'Merged {sid} (Rev {0}) into {target}',
    'Rev 순서: ':
        'Rev order: ',
    '합치지 못했습니다. 라이브러리는 그대로입니다 ({0})':
        'Could not merge. The library is unchanged ({0})',
    '{sid} 이(가) 라이브러리에 없습니다.':
        '{sid} is not in the library.',
    '그 사이에 대장이 바뀌었습니다. 다시 해 주세요.':
        'The index changed in the meantime. Try again.',
    '라이브러리 원본을 고친 뒤 아직 반영하지 않았습니다. 먼저 [다시 스캔]해 주세요.':
        'The library source file was edited and not yet applied. [Rescan] first.',
    '새 순서: ':
        'New order: ',
    '번호를 바꾸지 못했습니다. 라이브러리는 그대로입니다 ({0})':
        'Could not renumber the Revs. The library is unchanged ({0})',
    'Rev 목록이 대장과 다릅니다. 다시 해 주세요.':
        'The Rev list differs from the index. Try again.',
    ' (최신 r{0})':
        ' (latest r{0})',
    '끼워 넣을 자리가 맞지 않습니다 (r0~r{0} 다음).':
        'The insertion position is invalid (after r0–r{0}).',
    '새 Rev 로 올리지 못해 끼워 넣지 않았습니다:\n':
        'Could not save as a new Rev, so not inserted:\n',
    '덱에서 수정 · r{after} 다음에 끼워 넣음 (뒤 Rev 는 번호가 밀림)':
        'Edited in deck · inserted after r{after} (later Revs are renumbered)',
    '#{index} → r{new} (r{after} 다음). 최신은 r{top}':
        '#{index} → r{new} (after r{after}). Latest is r{top}',
    '최신 Rev 가 그대로 들어 있는 슬라이드만 이렇게 올릴 수 있습니다.\n내용을 고친 슬라이드는 [다시 스캔]이 알아서 올리고, 충돌은 현황 탭에서 처리합니다.':
        'Only slides that still contain the latest Rev unchanged can be raised this way.\nSlides with edited content are raised automatically by [Rescan]; conflicts are handled in the Status tab.',
    '라이브러리 원본도 고쳐져 있습니다. 먼저 [다시 스캔]해 주세요.':
        'The library source file was also edited. [Rescan] first.',
    '완전히 삭제했던 슬라이드. 스캔 때 새 슬라이드로 등록':
        'Slide that was permanently deleted. Registered as a new slide at scan',
    'Rev 끼워 넣기':
        'Insert Rev',
    'Rev 번호 조정':
        'Renumber Revs',
    'Rev 정리':
        'Tidy Revs',
    'Rev 제외':
        'Remove Rev',
    '간지':
        'Section divider',
    '개정':
        'Revise',
    '결론·요청':
        'Conclusion',
    '계획·일정':
        'Plan',
    '공통':
        'General',
    '교체 완료':
        'replaced',
    '구버전':
        'Outdated',
    '그림·화면':
        'Picture',
    '글·도형':
        'Text and shapes',
    '내용 일치':
        'Content match',
    '다시 등록 허용':
        'Allow re-registration',
    '대안·방안':
        'Solution',
    '대장':
        'Index',
    '덱 백업':
        'Deck backups',
    '덱에서 고침':
        'Edited in deck',
    '덱에서 뺌':
        'Remove from deck',
    '동영상':
        'Video',
    '되돌림':
        'Reverted',
    '되살림':
        'Restore',
    '등록':
        'Register',
    '로컬수정':
        'Edited in deck',
    '릴리즈':
        'Released',
    '목차':
        'Table of contents',
    '문제점':
        'Problem',
    '미등록':
        'Not registered',
    '바꾸지 못했습니다':
        'could not replace',
    '보관 정리':
        'Prune storage',
    '복제본':
        'Edited copy',
    '분리':
        'Split',
    '빈 슬라이드':
        'Blank slide',
    '오디오':
        'Audio',
    '오래 안 써 제외':
        'Removed as unused',
    '오래 안 쓴 슬라이드':
        'Long-unused slides',
    '온라인 전용':
        'Online only',
    '완전 삭제':
        'Delete permanently',
    '이전 Rev':
        'Previous Revs',
    '제외':
        'Remove',
    '제외 보관':
        'Removed-slide archive',
    '제외함':
        'Removed',
    '중복 정리':
        'Remove duplicates',
    '차트':
        'Chart',
    '참고·부록':
        'Appendix',
    '최신':
        'Latest',
    '충돌':
        'Conflict',
    '큰 파일':
        'Large file',
    '태그':
        'Tag',
    '태그 기록':
        'Write tags',
    '표':
        'Table',
    '표지':
        'Cover',
    '현재본':
        'Current files',
    '현황·배경':
        'Background',
    '효과':
        'Benefits',
    '  {sid}: 파일을 옮기지 못해 건너뜀 ({0})':
        '  {sid}: skipped, its files could not be moved ({0})',
    '사용처 엑셀이 다른 프로그램에서 열려 있어 갱신하지 못했습니다. 닫은 뒤 다시 스캔하면 맞춰집니다':
        'The where-used Excel file is open in another program, so it was not updated. Close it and rescan to update it',
    '읽는 사이에 없어짐':
        'disappeared while reading',
    '합치지 못했습니다 ({0}). {1}':
        'Could not merge ({0}). {1}',
    '번호를 바꾸지 못했습니다 ({0}). {1}':
        'Could not renumber the Revs ({0}). {1}',
    '다른 프로그램이 잡고 있어 제자리로 돌려놓지 못한 파일이 있습니다. 그 프로그램을 닫고 SlideLib 을 다시 켜면 돌려놓습니다':
        'Some files are held by another program and could not be put back. Close that program and restart SlideLib to put them back',
    '앞서 하던 일이 끝나지 않았거나 제자리로 돌려놓지 못한 파일이 있어 지금은 할 수 없습니다. 라이브러리의 파일을 열어 둔 프로그램을 닫고 잠시 뒤 다시 해 주세요':
        'Not possible right now: an earlier operation has not finished, or some of its files have not been put back. Close any program that has library files open and try again in a moment',
    '복구':
        'Recover',
    '\n\nID 단위로(현재본·이전 Rev·썸네일 함께) 지금 완전히 지웁니다. [제외한 슬라이드…]에서 되살릴 수 없습니다. 그 뒤의 새 덱에 나타나면 다시 등록됩니다. 지울까요?':
        '\n\nThey are deleted permanently now, by ID (current files, previous Revs and thumbnails together), and cannot be restored from [Removed slides…]. A slide is registered again if it appears in a new deck later. Delete?',
    '사용처 엑셀을 만들지 못했습니다.\n{path}':
        'Could not create the where-used Excel file.\n{path}',
    '합치기 전 {sid} r{rev}':
        'before merge {sid} r{rev}',
    'r{rev} 에서 번호 조정':
        'renumbered from r{rev}',
    '설정을 저장하지 못했습니다 ({0})':
        'Could not save the settings ({0})',
    '구성안을 적어 두지 못했습니다 ({0})':
        'Could not keep the outline ({0})',
}
