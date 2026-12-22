# ドメイン専用レビュースキル：メモリ管理（memory_mgmt）

## 検出ルール

### ルール MEM-01：不揮発メモリ（EEPROM/Flash）書込み中の電源断対策欠落
<!-- lineage: sample_ids=[MEM_SEED_001] | sources=[domain_seed] | hit_count=1 -->
- **判定条件**：EEPROM / Flash への書込み・消去仕様において、書込み途中の電源断（瞬断）発生時のデータ破壊検知（CRC / チェックサム / 二重化バンク）および復旧値（工場出荷初期値へのフォールバック等）が記載されていない場合。
- **原因区分**：`要件定義の不備・Inadequate Requirement Definition`

### ルール MEM-02：RAM/配列サイズとアドレス範囲・オーバーフロー保護の未記載
<!-- lineage: sample_ids=[MEM_SEED_002] | sources=[domain_seed] | hit_count=1 -->
- **判定条件**：バッファ・リングバッファ・配列領域の要件で、最大格納数・要素サイズ・フル（満杯）時の挙動（上書き / 破棄 / エラー返却）のいずれかが欠落している場合。
- **原因区分**：`要件定義の不備・Inadequate Requirement Definition`
