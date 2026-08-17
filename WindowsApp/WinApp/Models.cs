// Models.cs
using System.Collections.Generic;

namespace LeftHandDevice
{
    /// <summary>マクロ1ステップ（キー／マウス／コマンド／待機）。</summary>
    public class MacroStepConfig
    {
        public string Type { get; set; } = "KEY"; // KEY, MOUSE, CMD, WAIT, NONE, POWER_*
        public string Data { get; set; } = "";
    }

    /// <summary>トリガー条件付きパターン定義。</summary>
    public class PatternMacroConfig
    {
        public string Name { get; set; } = "";
        /// <summary>0=短押し, 1=長押し, 2=未使用(旧同時押し), 3=ダブルクリック, 4=ボリューム</summary>
        public int TriggerType { get; set; } = 0;
        /// <summary>対象ボタン (1〜5)。ボリューム時はエンコーダ番号。</summary>
        public int TriggerParam1 { get; set; } = 1;
        /// <summary>未使用（旧同時押しのボタン2）</summary>
        public int TriggerParam2 { get; set; } = 2;
        /// <summary>連続間隔 (ms)</summary>
        public int RepeatInterval { get; set; } = 200;
        public List<MacroStepConfig> Steps { get; set; } = new List<MacroStepConfig>();

        // ボリューム用の設定
        public int PotMin { get; set; } = 0;
        public int PotMax { get; set; } = 4095;
        public int VolLimit { get; set; } = 100;
    }
}
