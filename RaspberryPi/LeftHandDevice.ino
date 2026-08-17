/*
 * LeftHandDevice.ino
 * v2.1.0
 *
 * Raspberry Pi Pico 2 W 用 左手デバイスファームウェア
 * 短押し・長押し（Thunder_Sensor 準拠）・ダブルクリック・EEPROM 可変パターン
 */

#include <Keyboard.h>
#include <EEPROM.h>
#include <string.h>
#include <MouseAbsolute.h>

#ifndef KEY_KP_1
#define KEY_KP_1 0xE1
#define KEY_KP_2 0xE2
#define KEY_KP_3 0xE3
#define KEY_KP_4 0xE4
#define KEY_KP_5 0xE5
#define KEY_KP_6 0xE6
#define KEY_KP_7 0xE7
#define KEY_KP_8 0xE8
#define KEY_KP_9 0xE9
#define KEY_KP_0 0xEA
#endif
#ifndef KEY_KP_DOT
#define KEY_KP_DOT 0xEB
#endif
#ifndef KEY_KP_ENTER
#define KEY_KP_ENTER 0xE0
#endif

#ifndef KEY_HANKAKU_ZENKAKU
#define KEY_HANKAKU_ZENKAKU (136 + 0x35)
#endif
#ifndef KEY_PRINT_SCREEN
#define KEY_PRINT_SCREEN 0xCE
#endif
#ifndef KEY_SCROLL_LOCK
#define KEY_SCROLL_LOCK 0xCF
#endif
#ifndef KEY_PAUSE
#define KEY_PAUSE 0xD0
#endif
#ifndef KEY_MENU
#define KEY_MENU 0xED
#endif

#define EEPROM_SIZE 4096
#define CONFIG_MAGIC 0x1A2B3E06
#define CONFIG_HDR_SIZE 10
#define STEP_PAYLOAD_BYTES 34

const int PIN_BTN_MODE = 16;
const int PIN_LED_MODE = 10;
// ロータリーエンコーダ EC12E2420801 (24クリック)
// 基板改修後の配線: 旧パターンをカットし GPIO 直結
//   GP27 … エンコーダ A
//   GP26 … エンコーダ B
//   GND  … エンコーダ C（共通）
// 内部プルアップ使用。3.3V はエンコーダへ接続しないこと。
// 1クリック = 音量 volLimit%。
// 停止は A/B とも HIGH(11)。00 を通って 11 に戻ったときだけ 1 段（方向は戻り際の 01/10）。
// 回転方向が逆のときは ENC_INVERT を -1 に変更
// A/B が逆に付いている場合は PIN_ENC_A と PIN_ENC_B を入れ替える
const int PIN_ENC_A = 27;
const int PIN_ENC_B = 26;
const int ENC_INVERT = 1;
const unsigned long HID_PULSE_GAP_MS = 8;
const int PIN_BTN[5] = {17, 18, 19, 20, 21};
const int PIN_BTN_LED[5] = {11, 12, 13, 14, 15};
const int ALL_LEDS[6] = {10, 11, 12, 13, 14, 15};

bool isModeB = false;

enum ActionType {
  ACTION_NONE = 0,
  ACTION_KEY = 1,
  ACTION_MOUSE = 2,
  ACTION_CMD = 3,
  ACTION_WAIT = 4,
  ACTION_POWER = 5
};

enum PowerKind {
  POWER_SHUTDOWN = 0,
  POWER_REBOOT = 1,
  POWER_SLEEP = 2
};

struct MacroStep {
  uint8_t type;
  union {
    struct {
      uint8_t modifiers;
      char key;
    } keyData;
    struct {
      int16_t x;
      int16_t y;
    } mouseData;
    struct {
      uint16_t ms;
    } waitData;
    struct {
      uint8_t kind;
    } powerData;
    char cmdString[34];
  } payload;
};

struct PatternConfig {
  uint8_t triggerType; // 0=短押し, 1=長押し, 2=未使用(旧同時押し), 3=ダブルクリック, 4=ボリューム
  uint8_t param1;      // Btn 1..5 / Pot: 1=有効
  uint8_t param2;      // 未使用（旧同時押しのボタン2）
  uint8_t stepCount;
  uint16_t repeatInterval;
  MacroStep steps[10];
};

#define MAX_PATTERNS 20
struct DeviceConfig {
  uint32_t magic;
  uint8_t patternCount;
  uint16_t potMin;
  uint16_t potMax;
  uint8_t volLimit; // 音量刻みパーセント 2/4/6/8/10
  PatternConfig patterns[MAX_PATTERNS];
};

DeviceConfig config;

struct PhysicalButtonState {
  bool isPressed;
  uint8_t lastRaw;
  unsigned long lastDebounceTime;
  unsigned long lastToggleTime;
  unsigned long lastActionTime;
  unsigned long pressTime;
  unsigned long releaseTime;
  bool longPressTriggered;
  bool waitingSecondClick;
  bool releasePending;
  bool isDownReported;
  bool isActiveSimul;
  bool isContinuousActive;
  int continuousPatternIdx;
};
PhysicalButtonState pBtns[5];

uint8_t modeBtnState = HIGH;
uint8_t lastModeBtnReading = HIGH;
unsigned long lastModeBtnDebounceTime = 0;
const unsigned long MODE_BTN_DEBOUNCE = 50;
const unsigned long DEBOUNCE_DELAY = 50;
const unsigned long LONG_PRESS_DURATION_MS = 1000;
const unsigned long DOUBLE_CLICK_WINDOW = 400;

static bool pcVolumeMode = false;
static volatile int16_t encPendingClicks = 0;
static volatile int16_t encClickTotal = 0;
static volatile uint8_t encLastAb = 3;
static volatile bool encSawBothLow = false;
static volatile uint8_t encLastSide = 0;

static uint8_t hidVolKey = 0;
static uint8_t hidVolPulsesLeft = 0;
static unsigned long hidVolNextPulseMs = 0;

static uint8_t volumeHidPulses() {
  uint8_t pct = config.volLimit;
  if (pct < 2) pct = 2;
  if (pct > 10) pct = 10;
  uint8_t pulses = pct / 2;
  if (pulses < 1) pulses = 1;
  if (pulses > 5) pulses = 5;
  return pulses;
}

static void sendHidVolumePulse(uint8_t consumerKey) {
  Keyboard.consumerPress(consumerKey);
  Keyboard.consumerRelease();
}

static void queueHidVolumeStep(int direction) {
  hidVolKey = (direction > 0) ? 0xE9 : 0xEA;
  hidVolPulsesLeft = volumeHidPulses();
  hidVolNextPulseMs = millis();
}

static void processHidVolumeQueue(unsigned long now) {
  if (hidVolPulsesLeft == 0) return;
  if (now < hidVolNextPulseMs) return;

  sendHidVolumePulse(hidVolKey);
  hidVolPulsesLeft--;
  if (hidVolPulsesLeft > 0) {
    hidVolNextPulseMs = now + HID_PULSE_GAP_MS;
  }
}

static void applyVolumeStep(int direction) {
  if (direction == 0) return;
  queueHidVolumeStep(direction);
}

static uint8_t readEncoderAb() {
  return (uint8_t)(((digitalRead(PIN_ENC_A) == HIGH) ? 2 : 0) | ((digitalRead(PIN_ENC_B) == HIGH) ? 1 : 0));
}

static void encoderIsr() {
  uint8_t ab = readEncoderAb();
  if (ab == encLastAb) return;
  encLastAb = ab;

  if (ab == 0) {
    encSawBothLow = true;
    return;
  }
  if (ab == 1 || ab == 2) {
    encLastSide = ab;
    return;
  }
  if (ab != 3 || !encSawBothLow) return;

  encSawBothLow = false;
  int8_t dir = (encLastSide == 2) ? (int8_t)ENC_INVERT : (int8_t)(-ENC_INVERT);
  encPendingClicks += dir;
  encClickTotal += dir;
}

static void processEncoderClicks() {
  if (hidVolPulsesLeft > 0) return;

  noInterrupts();
  int16_t pending = encPendingClicks;
  if (pending == 0) {
    interrupts();
    return;
  }
  if (pending > 0) {
    encPendingClicks = (int16_t)(pending - 1);
    interrupts();
    applyVolumeStep(1);
  } else {
    encPendingClicks = (int16_t)(pending + 1);
    interrupts();
    applyVolumeStep(-1);
  }
}

static void resetEncoderState() {
  noInterrupts();
  encPendingClicks = 0;
  encClickTotal = 0;
  encLastAb = readEncoderAb();
  encSawBothLow = false;
  encLastSide = 0;
  interrupts();
  hidVolPulsesLeft = 0;
}

void playLedWave() {
  int waveDelay = 90;
  for (int i = 0; i < 6; i++) {
    digitalWrite(ALL_LEDS[i], HIGH);
    delay(waveDelay);
    digitalWrite(ALL_LEDS[i], LOW);
  }
  for (int i = 4; i >= 0; i--) {
    digitalWrite(ALL_LEDS[i], HIGH);
    delay(waveDelay);
    digitalWrite(ALL_LEDS[i], LOW);
  }
  if (isModeB) digitalWrite(PIN_LED_MODE, HIGH);
}

void briefLed(int ledPin) {
  digitalWrite(ledPin, HIGH);
  delay(300);
  digitalWrite(ledPin, LOW);
}

void briefLed2(int ledPin1, int ledPin2) {
  digitalWrite(ledPin1, HIGH);
  digitalWrite(ledPin2, HIGH);
  delay(300);
  digitalWrite(ledPin1, LOW);
  digitalWrite(ledPin2, LOW);
}

void flashLed(int ledPin) {
  digitalWrite(ledPin, HIGH);
  delay(150);
  digitalWrite(ledPin, LOW);
  delay(100);
  digitalWrite(ledPin, HIGH);
  delay(150);
  digitalWrite(ledPin, LOW);
}

void flashLed2(int ledPin1, int ledPin2) {
  digitalWrite(ledPin1, HIGH);
  digitalWrite(ledPin2, HIGH);
  delay(150);
  digitalWrite(ledPin1, LOW);
  digitalWrite(ledPin2, LOW);
  delay(100);
  digitalWrite(ledPin1, HIGH);
  digitalWrite(ledPin2, HIGH);
  delay(150);
  digitalWrite(ledPin1, LOW);
  digitalWrite(ledPin2, LOW);
}

static uint32_t crc32Update(uint32_t crc, uint8_t data) {
  crc ^= data;
  for (int i = 0; i < 8; i++) {
    if (crc & 1) crc = (crc >> 1) ^ 0xEDB88320UL;
    else crc >>= 1;
  }
  return crc;
}

static uint32_t crc32Buf(const uint8_t* data, uint16_t len) {
  uint32_t crc = 0xFFFFFFFFUL;
  for (uint16_t i = 0; i < len; i++) crc = crc32Update(crc, data[i]);
  return crc ^ 0xFFFFFFFFUL;
}

static bool eepWriteU8(uint16_t* off, uint8_t v) {
  if (*off >= EEPROM_SIZE) return false;
  EEPROM.write(*off, v);
  (*off)++;
  return true;
}

static bool eepWriteU16(uint16_t* off, uint16_t v) {
  return eepWriteU8(off, (uint8_t)(v & 0xFF)) && eepWriteU8(off, (uint8_t)(v >> 8));
}

static bool eepWriteU32(uint16_t* off, uint32_t v) {
  return eepWriteU16(off, (uint16_t)(v & 0xFFFF))
      && eepWriteU16(off, (uint16_t)(v >> 16));
}

static bool eepWriteBytes(uint16_t* off, const uint8_t* src, uint16_t n) {
  for (uint16_t i = 0; i < n; i++) {
    if (!eepWriteU8(off, src[i])) return false;
  }
  return true;
}

static bool eepReadU8(uint16_t* off, uint8_t* v) {
  if (*off >= EEPROM_SIZE) return false;
  *v = EEPROM.read(*off);
  (*off)++;
  return true;
}

static bool eepReadU16(uint16_t* off, uint16_t* v) {
  uint8_t lo = 0, hi = 0;
  if (!eepReadU8(off, &lo) || !eepReadU8(off, &hi)) return false;
  *v = (uint16_t)lo | ((uint16_t)hi << 8);
  return true;
}

static bool eepReadU32(uint16_t* off, uint32_t* v) {
  uint16_t lo = 0, hi = 0;
  if (!eepReadU16(off, &lo) || !eepReadU16(off, &hi)) return false;
  *v = (uint32_t)lo | ((uint32_t)hi << 16);
  return true;
}

static bool eepReadBytes(uint16_t* off, uint8_t* dst, uint16_t n) {
  for (uint16_t i = 0; i < n; i++) {
    if (!eepReadU8(off, &dst[i])) return false;
  }
  return true;
}

static uint16_t packedPayloadSize() {
  uint16_t n = 6;
  uint8_t count = config.patternCount;
  if (count > MAX_PATTERNS) count = MAX_PATTERNS;
  for (uint8_t i = 0; i < count; i++) {
    uint8_t steps = config.patterns[i].stepCount;
    if (steps > 10) steps = 10;
    n += 6 + (uint16_t)steps * (1 + STEP_PAYLOAD_BYTES);
  }
  return n;
}

static uint8_t eepPayload[EEPROM_SIZE - CONFIG_HDR_SIZE];

static bool packConfigToEeprom() {
  uint16_t payloadLen = packedPayloadSize();
  if ((uint16_t)(CONFIG_HDR_SIZE + payloadLen) > EEPROM_SIZE) return false;

  uint16_t w = 0;
  eepPayload[w++] = config.patternCount > MAX_PATTERNS ? MAX_PATTERNS : config.patternCount;
  eepPayload[w++] = (uint8_t)(config.potMin & 0xFF);
  eepPayload[w++] = (uint8_t)(config.potMin >> 8);
  eepPayload[w++] = (uint8_t)(config.potMax & 0xFF);
  eepPayload[w++] = (uint8_t)(config.potMax >> 8);
  eepPayload[w++] = config.volLimit;

  uint8_t count = eepPayload[0];
  for (uint8_t i = 0; i < count; i++) {
    PatternConfig* pat = &config.patterns[i];
    uint8_t steps = pat->stepCount > 10 ? 10 : pat->stepCount;
    eepPayload[w++] = pat->triggerType;
    eepPayload[w++] = pat->param1;
    eepPayload[w++] = pat->param2;
    eepPayload[w++] = steps;
    eepPayload[w++] = (uint8_t)(pat->repeatInterval & 0xFF);
    eepPayload[w++] = (uint8_t)(pat->repeatInterval >> 8);
    for (uint8_t s = 0; s < steps; s++) {
      eepPayload[w++] = pat->steps[s].type;
      memcpy(eepPayload + w, pat->steps[s].payload.cmdString, STEP_PAYLOAD_BYTES);
      w += STEP_PAYLOAD_BYTES;
    }
  }
  if (w != payloadLen) return false;

  uint32_t crc = crc32Buf(eepPayload, payloadLen);
  uint16_t off = 0;
  if (!eepWriteU32(&off, CONFIG_MAGIC)) return false;
  if (!eepWriteU16(&off, payloadLen)) return false;
  if (!eepWriteU32(&off, crc)) return false;
  if (!eepWriteBytes(&off, eepPayload, payloadLen)) return false;
  return EEPROM.commit();
}

static bool unpackConfigFromEeprom() {
  uint16_t off = 0;
  uint32_t magic = 0;
  uint16_t payloadLen = 0;
  uint32_t crcStored = 0;
  if (!eepReadU32(&off, &magic) || magic != CONFIG_MAGIC) return false;
  if (!eepReadU16(&off, &payloadLen)) return false;
  if (payloadLen == 0 || payloadLen > EEPROM_SIZE - CONFIG_HDR_SIZE) return false;
  if (!eepReadU32(&off, &crcStored)) return false;
  if (!eepReadBytes(&off, eepPayload, payloadLen)) return false;
  if (crc32Buf(eepPayload, payloadLen) != crcStored) return false;
  if (payloadLen < 6) return false;

  memset(&config, 0, sizeof(config));
  config.magic = CONFIG_MAGIC;
  uint16_t r = 0;
  uint8_t count = eepPayload[r++];
  config.potMin = (uint16_t)eepPayload[r] | ((uint16_t)eepPayload[r + 1] << 8);
  r += 2;
  config.potMax = (uint16_t)eepPayload[r] | ((uint16_t)eepPayload[r + 1] << 8);
  r += 2;
  config.volLimit = eepPayload[r++];
  if (count > MAX_PATTERNS) count = MAX_PATTERNS;
  config.patternCount = count;

  for (uint8_t i = 0; i < count; i++) {
    if (r + 6 > payloadLen) return false;
    PatternConfig* pat = &config.patterns[i];
    pat->triggerType = eepPayload[r++];
    pat->param1 = eepPayload[r++];
    pat->param2 = eepPayload[r++];
    uint8_t steps = eepPayload[r++];
    if (steps > 10) steps = 10;
    pat->stepCount = steps;
    pat->repeatInterval = (uint16_t)eepPayload[r] | ((uint16_t)eepPayload[r + 1] << 8);
    r += 2;
    for (uint8_t s = 0; s < steps; s++) {
      if (r + 1 + STEP_PAYLOAD_BYTES > payloadLen) return false;
      memset(&pat->steps[s], 0, sizeof(MacroStep));
      pat->steps[s].type = eepPayload[r++];
      memcpy(pat->steps[s].payload.cmdString, eepPayload + r, STEP_PAYLOAD_BYTES);
      r += STEP_PAYLOAD_BYTES;
    }
  }
  return true;
}

static void applyDefaultConfig() {
  memset(&config, 0, sizeof(config));
  config.magic = CONFIG_MAGIC;
  config.patternCount = 0;
  config.potMin = 0;
  config.potMax = 4095;
  config.volLimit = 2;
}

void loadConfig() {
  if (!unpackConfigFromEeprom()) {
    applyDefaultConfig();
    packConfigToEeprom();
  }
  if (config.volLimit != 2 && config.volLimit != 4 && config.volLimit != 6
      && config.volLimit != 8 && config.volLimit != 10) {
    config.volLimit = 2;
  }
}

bool saveConfig() {
  config.magic = CONFIG_MAGIC;
  return packConfigToEeprom();
}

static uint8_t lookupNamedKey(const char* s) {
  if (s == NULL || s[0] == '\0' || strcmp(s, "NONE") == 0) return 0;
  if (strcmp(s, "Enter") == 0) return KEY_RETURN;
  if (strcmp(s, "Esc") == 0) return KEY_ESC;
  if (strcmp(s, "Space") == 0) return ' ';
  if (strcmp(s, "Tab") == 0) return KEY_TAB;
  if (strcmp(s, "Backspace") == 0) return KEY_BACKSPACE;
  if (strcmp(s, "Delete") == 0) return KEY_DELETE;
  if (strcmp(s, "Insert") == 0) return KEY_INSERT;
  if (strcmp(s, "Home") == 0) return KEY_HOME;
  if (strcmp(s, "End") == 0) return KEY_END;
  if (strcmp(s, "PageUp") == 0) return KEY_PAGE_UP;
  if (strcmp(s, "PageDown") == 0) return KEY_PAGE_DOWN;
  if (strcmp(s, "Left") == 0) return KEY_LEFT_ARROW;
  if (strcmp(s, "Right") == 0) return KEY_RIGHT_ARROW;
  if (strcmp(s, "Up") == 0) return KEY_UP_ARROW;
  if (strcmp(s, "Down") == 0) return KEY_DOWN_ARROW;
  if (strcmp(s, "CapsLock") == 0) return KEY_CAPS_LOCK;
  if (strcmp(s, "PrintScreen") == 0) return KEY_PRINT_SCREEN;
  if (strcmp(s, "ScrollLock") == 0) return KEY_SCROLL_LOCK;
  if (strcmp(s, "Pause") == 0) return KEY_PAUSE;
  if (strcmp(s, "Menu") == 0) return KEY_MENU;
  if (strcmp(s, "Win") == 0) return KEY_LEFT_GUI;
  if (strcmp(s, "Ctrl") == 0) return KEY_LEFT_CTRL;
  if (strcmp(s, "Shift") == 0) return KEY_LEFT_SHIFT;
  if (strcmp(s, "Alt") == 0) return KEY_LEFT_ALT;
  if (strcmp(s, "NumPad0") == 0 || strcmp(s, "NumberPad0") == 0) return KEY_KP_0;
  if (strcmp(s, "NumPad1") == 0 || strcmp(s, "NumberPad1") == 0) return KEY_KP_1;
  if (strcmp(s, "NumPad2") == 0 || strcmp(s, "NumberPad2") == 0) return KEY_KP_2;
  if (strcmp(s, "NumPad3") == 0 || strcmp(s, "NumberPad3") == 0) return KEY_KP_3;
  if (strcmp(s, "NumPad4") == 0 || strcmp(s, "NumberPad4") == 0) return KEY_KP_4;
  if (strcmp(s, "NumPad5") == 0 || strcmp(s, "NumberPad5") == 0) return KEY_KP_5;
  if (strcmp(s, "NumPad6") == 0 || strcmp(s, "NumberPad6") == 0) return KEY_KP_6;
  if (strcmp(s, "NumPad7") == 0 || strcmp(s, "NumberPad7") == 0) return KEY_KP_7;
  if (strcmp(s, "NumPad8") == 0 || strcmp(s, "NumberPad8") == 0) return KEY_KP_8;
  if (strcmp(s, "NumPad9") == 0 || strcmp(s, "NumberPad9") == 0) return KEY_KP_9;
  if (strcmp(s, "NumPadDot") == 0 || strcmp(s, "NumberPadDecimal") == 0) return KEY_KP_DOT;
  if (strcmp(s, "NumPadAdd") == 0 || strcmp(s, "NumberPadAdd") == 0) return KEY_KP_PLUS;
  if (strcmp(s, "NumPadSubtract") == 0 || strcmp(s, "NumberPadSubtract") == 0) return KEY_KP_MINUS;
  if (strcmp(s, "NumPadMultiply") == 0 || strcmp(s, "NumberPadMultiply") == 0) return KEY_KP_ASTERISK;
  if (strcmp(s, "NumPadDivide") == 0 || strcmp(s, "NumberPadDivide") == 0) return KEY_KP_SLASH;
  if (strcmp(s, "NumPadEnter") == 0 || strcmp(s, "NumberPadEnter") == 0) return KEY_KP_ENTER;
  if (strcmp(s, "HankakuZenkaku") == 0 || strcmp(s, "Kanji") == 0) return KEY_HANKAKU_ZENKAKU;
  if (strcmp(s, "F1") == 0) return KEY_F1;
  if (strcmp(s, "F2") == 0) return KEY_F2;
  if (strcmp(s, "F3") == 0) return KEY_F3;
  if (strcmp(s, "F4") == 0) return KEY_F4;
  if (strcmp(s, "F5") == 0) return KEY_F5;
  if (strcmp(s, "F6") == 0) return KEY_F6;
  if (strcmp(s, "F7") == 0) return KEY_F7;
  if (strcmp(s, "F8") == 0) return KEY_F8;
  if (strcmp(s, "F9") == 0) return KEY_F9;
  if (strcmp(s, "F10") == 0) return KEY_F10;
  if (strcmp(s, "F11") == 0) return KEY_F11;
  if (strcmp(s, "F12") == 0) return KEY_F12;
  if (s[1] == '\0') return (uint8_t)s[0];
  return 0;
}

static void executeWinR(const char* cmd) {
  Keyboard.press(KEY_LEFT_GUI);
  Keyboard.press('r');
  delay(50);
  Keyboard.releaseAll();
  delay(200);
  Keyboard.print(cmd);
  delay(50);
  Keyboard.press(KEY_RETURN);
  delay(50);
  Keyboard.releaseAll();
}

static void tapHidKey(uint8_t k) {
  Keyboard.press(k);
  delay(50);
  Keyboard.release(k);
}

// 日本語 Windows の Win+X クイックリンク。シャットダウンと再起動は最後のキーだけ違う。
static void executeWinXPower(char lastKey) {
  Keyboard.press(KEY_LEFT_GUI);
  Keyboard.press('x');
  delay(50);
  Keyboard.releaseAll();
  delay(400);
  tapHidKey('u');
  delay(200);
  tapHidKey((uint8_t)lastKey);
}

static void executePowerHid(uint8_t kind) {
  if (kind == POWER_SLEEP) {
    Keyboard.consumerPress(KEY_SLEEP);
    delay(50);
    Keyboard.consumerRelease();
    return;
  }
  if (kind == POWER_SHUTDOWN) executeWinXPower('u');
  else if (kind == POWER_REBOOT) executeWinXPower('r');
}

static bool patternContainsPower(int patIndex) {
  if (patIndex < 0 || patIndex >= config.patternCount) return false;
  PatternConfig* pat = &config.patterns[patIndex];
  for (int i = 0; i < pat->stepCount; i++) {
    if (pat->steps[i].type == ACTION_POWER) return true;
  }
  return false;
}

static int findPattern(uint8_t triggerType, int btnIdx) {
  for (int i = 0; i < config.patternCount; i++) {
    PatternConfig* pat = &config.patterns[i];
    if (pat->stepCount == 0) continue;
    if (pat->triggerType == triggerType && (pat->param1 - 1) == btnIdx)
      return i;
  }
  return -1;
}

static bool hasDoublePattern(int btnIdx) {
  return findPattern(3, btnIdx) >= 0;
}

void executePattern(int patIndex) {
  if (patIndex < 0 || patIndex >= config.patternCount) return;
  PatternConfig* pat = &config.patterns[patIndex];

  for (int i = 0; i < pat->stepCount; i++) {
    MacroStep* step = &pat->steps[i];

    if (step->type == ACTION_NONE) {
      // 無効
    } else if (step->type == ACTION_KEY) {
      uint8_t mods = step->payload.keyData.modifiers;
      if (mods & 1) Keyboard.press(KEY_LEFT_CTRL);
      if (mods & 2) Keyboard.press(KEY_LEFT_SHIFT);
      if (mods & 4) Keyboard.press(KEY_LEFT_ALT);
      if (mods & 8) Keyboard.press(KEY_LEFT_GUI);

      char k = step->payload.keyData.key;
      if (k != 0) Keyboard.press(k);

      delay(10);
      Keyboard.releaseAll();

    } else if (step->type == ACTION_MOUSE) {
      MouseAbsolute.move(step->payload.mouseData.x, step->payload.mouseData.y);
      delay(20);
      MouseAbsolute.click(MOUSE_LEFT);
      delay(10);

    } else if (step->type == ACTION_WAIT) {
      delay(step->payload.waitData.ms);

    } else if (step->type == ACTION_CMD) {
      executeWinR(step->payload.cmdString);

    } else if (step->type == ACTION_POWER) {
      executePowerHid(step->payload.powerData.kind);
    }
    delay(10);
  }
}

static void firePatternWithFeedback(int pIdx, int btnA, int btnB, bool allowContinuous) {
  executePattern(pIdx);
  bool canCont = allowContinuous && isModeB && !patternContainsPower(pIdx);
  if (canCont) {
    pBtns[btnA].isContinuousActive = true;
    pBtns[btnA].continuousPatternIdx = pIdx;
    pBtns[btnA].lastActionTime = millis();
    digitalWrite(PIN_BTN_LED[btnA], HIGH);
    if (btnB >= 0 && btnB <= 4) {
      pBtns[btnB].isContinuousActive = true;
      pBtns[btnB].continuousPatternIdx = pIdx;
      pBtns[btnB].lastActionTime = millis();
      digitalWrite(PIN_BTN_LED[btnB], HIGH);
      Serial.print("CONTINUOUS_START:");
      Serial.print(btnA);
      Serial.print(":");
      Serial.println(btnB);
    } else {
      Serial.print("CONTINUOUS_START:");
      Serial.println(btnA);
    }
  } else {
    if (btnB >= 0 && btnB <= 4)
      briefLed2(PIN_BTN_LED[btnA], PIN_BTN_LED[btnB]);
    else
      briefLed(PIN_BTN_LED[btnA]);
  }
}

static void stopContinuous(int i) {
  int stoppingPattern = pBtns[i].continuousPatternIdx;
  pBtns[i].isContinuousActive = false;
  pBtns[i].continuousPatternIdx = -1;
  digitalWrite(PIN_BTN_LED[i], LOW);
  Serial.print("CONTINUOUS_STOP:");
  Serial.println(i);
  pBtns[i].isDownReported = true;
  pBtns[i].longPressTriggered = true;
  pBtns[i].waitingSecondClick = false;
  pBtns[i].releasePending = false;

  for (int k = 0; k < 5; k++) {
    if (k != i && pBtns[k].isContinuousActive && pBtns[k].continuousPatternIdx == stoppingPattern) {
      pBtns[k].isContinuousActive = false;
      pBtns[k].continuousPatternIdx = -1;
      digitalWrite(PIN_BTN_LED[k], LOW);
      Serial.print("CONTINUOUS_STOP:");
      Serial.println(k);
      pBtns[k].waitingSecondClick = false;
      pBtns[k].releasePending = false;
    }
  }
}

void handleSerialCommand(char* cmdLine) {
  if (strncmp(cmdLine, "WAVE", 4) == 0) {
    playLedWave();
    return;
  }

  if (strncmp(cmdLine, "CLEAR_ALL", 9) == 0) {
    config.patternCount = 0;
    return;
  }

  if (strncmp(cmdLine, "ADD_PATTERN:", 12) == 0) {
    if (config.patternCount >= MAX_PATTERNS) return;
    char* token = strtok(cmdLine + 12, ":");
    if (!token) return;

    int pIdx = config.patternCount;
    config.patterns[pIdx].triggerType = atoi(token);
    config.patterns[pIdx].param1 = atoi(strtok(NULL, ":"));
    config.patterns[pIdx].param2 = atoi(strtok(NULL, ":"));
    config.patterns[pIdx].repeatInterval = atoi(strtok(NULL, ":"));
    config.patterns[pIdx].stepCount = atoi(strtok(NULL, ":"));
    config.patternCount++;
    return;
  }

  if (strncmp(cmdLine, "SET_STEP:", 9) == 0) {
    strtok(cmdLine, ":");
    int pIdx = atoi(strtok(NULL, ":"));
    int sIdx = atoi(strtok(NULL, ":"));
    char* typeStr = strtok(NULL, ":");
    char* dataStr = strtok(NULL, "");

    if (pIdx >= config.patternCount || sIdx >= 10 || typeStr == NULL) return;
    if (dataStr == NULL) dataStr = (char*)"";
    MacroStep* step = &config.patterns[pIdx].steps[sIdx];
    memset(step, 0, sizeof(MacroStep));

    if (strcmp(typeStr, "NONE") == 0) {
      step->type = ACTION_NONE;
    }
    else if (strcmp(typeStr, "KEY") == 0) {
      step->type = ACTION_KEY;
      uint8_t mods = 0;
      while (char* plus = strchr(dataStr, '+')) {
        *plus = '\0';
        if (strstr(dataStr, "Ctrl")) mods |= 1;
        if (strstr(dataStr, "Shift")) mods |= 2;
        if (strstr(dataStr, "Alt")) mods |= 4;
        if (strstr(dataStr, "Win")) mods |= 8;
        dataStr = plus + 1;
      }
      step->payload.keyData.key = (char)lookupNamedKey(dataStr);
      step->payload.keyData.modifiers = mods;
    }
    else if (strcmp(typeStr, "MOUSE") == 0) {
      step->type = ACTION_MOUSE;
      char* comma = strchr(dataStr, ',');
      if (comma) {
        *comma = '\0';
        step->payload.mouseData.x = atoi(dataStr);
        step->payload.mouseData.y = atoi(comma + 1);
      }
    }
    else if (strcmp(typeStr, "WAIT") == 0) {
      step->type = ACTION_WAIT;
      step->payload.waitData.ms = atoi(dataStr);
    }
    else if (strcmp(typeStr, "CMD") == 0) {
      step->type = ACTION_CMD;
      strncpy(step->payload.cmdString, dataStr, 33);
      step->payload.cmdString[33] = '\0';
    }
    else if (strcmp(typeStr, "POWER_SHUTDOWN") == 0) {
      step->type = ACTION_POWER;
      step->payload.powerData.kind = POWER_SHUTDOWN;
    }
    else if (strcmp(typeStr, "POWER_REBOOT") == 0) {
      step->type = ACTION_POWER;
      step->payload.powerData.kind = POWER_REBOOT;
    }
    else if (strcmp(typeStr, "POWER_SLEEP") == 0) {
      step->type = ACTION_POWER;
      step->payload.powerData.kind = POWER_SLEEP;
    }
    return;
  }

  if (strncmp(cmdLine, "SAVE_CONFIG", 11) == 0) {
    if (saveConfig()) Serial.println("SAVE_OK");
    else Serial.println("SAVE_ERR");
    return;
  }
  if (strncmp(cmdLine, "GET_ADC", 7) == 0) {
    Serial.print("ADC:");
    Serial.println(encClickTotal);
    return;
  }
  if (strncmp(cmdLine, "SET_POT_CONFIG:", 15) == 0) {
    char buf[48];
    strncpy(buf, cmdLine + 15, 47);
    buf[47] = '\0';
    strtok(buf, ":");
    strtok(NULL, ":");
    char* pctStr = strtok(NULL, ":");
    int pct = pctStr ? atoi(pctStr) : 2;
    if (pct != 2 && pct != 4 && pct != 6 && pct != 8 && pct != 10) pct = 2;
    config.potMin = 0;
    config.potMax = 4095;
    config.volLimit = (uint8_t)pct;
    return;
  }
  if (strncmp(cmdLine, "VOL_RESET", 9) == 0) {
    resetEncoderState();
    return;
  }
  if (strncmp(cmdLine, "PC_VOLUME_MODE:", 15) == 0) {
    pcVolumeMode = false;
    return;
  }
  if (strncmp(cmdLine, "FLASH_BUTTONS:", 14) == 0) {
    char cmdCopy[32];
    strncpy(cmdCopy, cmdLine, 31);
    cmdCopy[31] = '\0';

    strtok(cmdCopy, ":");
    char* b1Str = strtok(NULL, ":");
    char* b2Str = strtok(NULL, ":");

    int b1 = b1Str ? atoi(b1Str) : -1;
    int b2 = b2Str ? atoi(b2Str) : -1;

    if (b1 >= 0 && b1 < 5 && b2 >= 0 && b2 < 5) {
      flashLed2(PIN_BTN_LED[b1], PIN_BTN_LED[b2]);
    } else if (b1 >= 0 && b1 < 5) {
      flashLed(PIN_BTN_LED[b1]);
    }
    return;
  }

  if (strncmp(cmdLine, "FLASH_ALL_BTNS", 14) == 0) {
    for (int i = 0; i < 5; i++) digitalWrite(PIN_BTN_LED[i], HIGH);
    delay(150);
    for (int i = 0; i < 5; i++) digitalWrite(PIN_BTN_LED[i], LOW);
    delay(100);
    for (int i = 0; i < 5; i++) digitalWrite(PIN_BTN_LED[i], HIGH);
    delay(150);
    for (int i = 0; i < 5; i++) digitalWrite(PIN_BTN_LED[i], LOW);
    return;
  }
}

void setup() {
  Serial.begin(115200);
  Keyboard.begin();
  MouseAbsolute.begin();
  EEPROM.begin(EEPROM_SIZE);
  loadConfig();

  pinMode(PIN_ENC_A, INPUT_PULLUP);
  pinMode(PIN_ENC_B, INPUT_PULLUP);
  pinMode(9, INPUT);

  pinMode(PIN_BTN_MODE, INPUT_PULLUP);
  pinMode(PIN_LED_MODE, OUTPUT);
  digitalWrite(PIN_LED_MODE, LOW);

  unsigned long current = millis();
  for (int i = 0; i < 5; i++) {
    pinMode(PIN_BTN[i], INPUT_PULLUP);
    pinMode(PIN_BTN_LED[i], OUTPUT);
    digitalWrite(PIN_BTN_LED[i], LOW);

    pBtns[i].isPressed = false;
    pBtns[i].lastRaw = HIGH;
    pBtns[i].lastDebounceTime = current;
    pBtns[i].lastToggleTime = current;
    pBtns[i].lastActionTime = current;
    pBtns[i].pressTime = current;
    pBtns[i].releaseTime = current;
    pBtns[i].longPressTriggered = false;
    pBtns[i].waitingSecondClick = false;
    pBtns[i].releasePending = false;
    pBtns[i].isDownReported = false;
    pBtns[i].isActiveSimul = false;
    pBtns[i].isContinuousActive = false;
    pBtns[i].continuousPatternIdx = -1;
  }

  playLedWave();
  resetEncoderState();
  attachInterrupt(digitalPinToInterrupt(PIN_ENC_A), encoderIsr, CHANGE);
  attachInterrupt(digitalPinToInterrupt(PIN_ENC_B), encoderIsr, CHANGE);
}

char serialBuffer[128];
int serialIdx = 0;

void loop() {
  unsigned long currentTime = millis();

  while (Serial.available() > 0) {
    char c = Serial.read();
    if (c == '\n' || c == '\r') {
      if (serialIdx > 0) {
        serialBuffer[serialIdx] = '\0';
        handleSerialCommand(serialBuffer);
        serialIdx = 0;
      }
    } else if (serialIdx < 127) {
      serialBuffer[serialIdx++] = c;
    }
  }

  int modeBtnReading = digitalRead(PIN_BTN_MODE);
  if (modeBtnReading != lastModeBtnReading) {
    lastModeBtnDebounceTime = currentTime;
  }
  if ((currentTime - lastModeBtnDebounceTime) > MODE_BTN_DEBOUNCE) {
    if (modeBtnReading != modeBtnState) {
      modeBtnState = modeBtnReading;
      if (modeBtnState == LOW) {
        isModeB = !isModeB;
      }
    }
  }
  lastModeBtnReading = modeBtnReading;

  processHidVolumeQueue(currentTime);
  processEncoderClicks();

  // Thunder_Sensor 準拠: 50ms デバウンス、押下時刻記録
  for (int i = 0; i < 5; i++) {
    uint8_t reading = digitalRead(PIN_BTN[i]);
    if (reading != pBtns[i].lastRaw) {
      pBtns[i].lastDebounceTime = currentTime;
    }
    if ((currentTime - pBtns[i].lastDebounceTime) > DEBOUNCE_DELAY) {
      bool pressed = (reading == LOW);
      if (pressed != pBtns[i].isPressed) {
        pBtns[i].isPressed = pressed;
        pBtns[i].lastToggleTime = currentTime;

        if (pressed) {
          if (pBtns[i].isContinuousActive) {
            stopContinuous(i);
          } else if (pBtns[i].waitingSecondClick
                     && (currentTime - pBtns[i].releaseTime) <= DOUBLE_CLICK_WINDOW) {
            pBtns[i].waitingSecondClick = false;
            pBtns[i].releasePending = false;
            pBtns[i].pressTime = currentTime;
            pBtns[i].longPressTriggered = true;
            int dbl = findPattern(3, i);
            if (dbl >= 0 && !pBtns[i].isActiveSimul) {
              pBtns[i].isDownReported = true;
              firePatternWithFeedback(dbl, i, -1, false);
            } else {
              pBtns[i].isDownReported = true;
            }
          } else {
            pBtns[i].waitingSecondClick = false;
            pBtns[i].releasePending = false;
            pBtns[i].pressTime = currentTime;
            pBtns[i].longPressTriggered = false;
            pBtns[i].isDownReported = false;
            pBtns[i].isActiveSimul = false;
          }
        } else {
          pBtns[i].releaseTime = currentTime;
          if (!pBtns[i].longPressTriggered && !pBtns[i].isDownReported && !pBtns[i].isActiveSimul)
            pBtns[i].releasePending = true;
        }
      }
    }
    pBtns[i].lastRaw = reading;
  }

  for (int i = 0; i < 5; i++) {
    if (pBtns[i].isContinuousActive && pBtns[i].continuousPatternIdx >= 0) {
      int pIdx = pBtns[i].continuousPatternIdx;
      if (pIdx < config.patternCount && !patternContainsPower(pIdx)) {
        PatternConfig* pat = &config.patterns[pIdx];
        if (pat->repeatInterval > 0 && currentTime - pBtns[i].lastActionTime >= pat->repeatInterval) {
          pBtns[i].lastActionTime = currentTime;
          executePattern(pIdx);
        }
      }
    }
  }

  if (config.patternCount == 0) goto skipTrigger;

  // 長押し (Type 1): 押下中 1000ms で発火
  for (int i = 0; i < 5; i++) {
    if (!pBtns[i].isPressed) continue;
    if (pBtns[i].longPressTriggered || pBtns[i].isDownReported || pBtns[i].isActiveSimul) continue;
    if (currentTime - pBtns[i].pressTime <= LONG_PRESS_DURATION_MS) continue;

    pBtns[i].longPressTriggered = true;
    pBtns[i].waitingSecondClick = false;
    int longIdx = findPattern(1, i);
    if (longIdx >= 0) {
      pBtns[i].isDownReported = true;
      firePatternWithFeedback(longIdx, i, -1, true);
    }
  }

  // 短押し (Type 0): 離したとき。ダブルがあれば 400ms 待ち
  for (int i = 0; i < 5; i++) {
    if (pBtns[i].isPressed) continue;
    if (pBtns[i].isDownReported || pBtns[i].isActiveSimul) {
      pBtns[i].waitingSecondClick = false;
      pBtns[i].releasePending = false;
      continue;
    }

    if (pBtns[i].waitingSecondClick) {
      if (currentTime - pBtns[i].releaseTime > DOUBLE_CLICK_WINDOW) {
        pBtns[i].waitingSecondClick = false;
        pBtns[i].isDownReported = true;
        int shortIdx = findPattern(0, i);
        if (shortIdx >= 0)
          firePatternWithFeedback(shortIdx, i, -1, true);
      }
      continue;
    }

    if (!pBtns[i].releasePending) continue;
    if (pBtns[i].longPressTriggered) {
      pBtns[i].releasePending = false;
      continue;
    }

    pBtns[i].releasePending = false;
    if (hasDoublePattern(i)) {
      pBtns[i].waitingSecondClick = true;
    } else {
      pBtns[i].isDownReported = true;
      int shortIdx = findPattern(0, i);
      if (shortIdx >= 0)
        firePatternWithFeedback(shortIdx, i, -1, true);
    }
  }

skipTrigger:
  digitalWrite(PIN_LED_MODE, isModeB ? HIGH : LOW);
}
