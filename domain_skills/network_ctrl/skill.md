# ドメイン専用レビュースキル：ネットワーク制御（network_ctrl）

## 検出ルール

### ルール NET-01：通信タイムアウト確定時間と正常復帰条件の欠落
<!-- lineage: sample_ids=[NET_SEED_001] | sources=[domain_seed] | hit_count=1 -->
- **判定条件**：受信途絶・タイムアウト検知仕様において、検知時間（または連続未受信回数）と通信再開時のエラー解除条件が揃っていない場合。
- **原因区分**：`要件定義の不備・Inadequate Requirement Definition`

### ルール NET-02：フレーム異常（CRC / Aliveカウンタ / DLC不一致）時の代替値未定義
<!-- lineage: sample_ids=[NET_SEED_002] | sources=[domain_seed] | hit_count=1 -->
- **判定条件**：受信フレーム異常検知時に、該当信号値を前回値保持するのかフェールセーフ値へ置換するのかが明記されていない場合。
- **原因区分**：`要件定義の不備・Inadequate Requirement Definition`
