/*
 * LeftHandDevice.ino
 * v2.0.3
 *
 * Raspberry Pi Pico 2 W 用 左手デバイスファームウェア
 * 短押し・長押し（Thunder_Sensor 準拠）・同時押し・ダブルクリック・EEPROM 可変パターン
 */

#include <Keyboard.h>
#include <EEPROM.h>
#include <string.h>
#include <MouseAbsolute.h>
#include <USB.h>
#include "class/hid/hid_device.h"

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

#ifndef KEY_HANKAKU_ZENKAKU
#define KEY_HANKAKU_ZENKAKU (136 + 0x35)
#endif

static const uint8_t DESC_HID_SYSTEM_CONTROL[] = {
  TUD_HID_REPORT_DESC_SYSTEM_CONTROL(HID_REPORT_ID(1))
};
static uint8_t hidSystemLocalId = 0;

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
// 回転方向が逆のときは ENC_INVERT を -1 に変更
// A/B が逆に付いている場合は PIN_ENC_A と PIN_ENC_B を入れ替える
const int PIN_ENC_A = 27;
const int PIN_ENC_B = 26;
const int ENC_STEPS_PER_DETENT = 4;
const int ENC_INVERT = 1;
const unsigned long ENC_MIN_STEP_MS = 30;
const unsigned long ENC_DETENT_LOCKOUT_MS = 45;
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
  uint8_t triggerType; // 0=短押し, 1=長押し, 2=同時押し, 3=ダブルクリック, 4=ボリューム
  uint8_t param1;      // Btn 1..5 / Pot: 1=有効
  uint8_t param2;      // 同時押しのボタン2 / 他は未使用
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
const unsigned long SIMUL_WINDOW = 50;

static bool pcVolumeMode = false;
static int16_t encoderAccum = 0;
static int16_t encoderDetentBase = 0;
static uint8_t encLastQuadrature = 0;
static unsigned long encLastStepMs = 0;
static unsigned long encDetentLockoutUntilMs = 0;

static uint8_t hidVolKey = 0;
static uint8_t hidVolPulsesLeft = 0;
static unsigned long hidVolNextPulseMs = 0;

static const int8_t ENC_TABLE[] = {
   0, -1,  1,  0,
   1,  0,  0, -1,
  -1,  0,  0,  1,
   0,  1, -1,  0
};

static uint8_t readEncoderState() {
  return ((uint8_t)digitalRead(PIN_ENC_A) << 1) | (uint8_t)digitalRead(PIN_ENC_B);
}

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

static void processEncoderVolume(unsigned long now) {
  if (now < encDetentLockoutUntilMs) return;
  if (now - encLastStepMs < ENC_MIN_STEP_MS) return;

  if (encoderAccum - encoderDetentBase >= ENC_STEPS_PER_DETENT) {
    applyVolumeStep(ENC_INVERT);
    encoderDetentBase = encoderAccum;
    encLastStepMs = now;
    encDetentLockoutUntilMs = now + ENC_DETENT_LOCKOUT_MS;
  } else if (encoderDetentBase - encoderAccum >= ENC_STEPS_PER_DETENT) {
    applyVolumeStep(-ENC_INVERT);
    encoderDetentBase = encoderAccum;
    encLastStepMs = now;
    encDetentLockoutUntilMs = now + ENC_DETENT_LOCKOUT_MS;
  }
}

static void pollEncoder(unsigned long now) {
  uint8_t state = readEncoderState();
  if (state != encLastQuadrature) {
    uint8_t index = (encLastQuadrature << 2) | state;
    int8_t delta = ENC_TABLE[index & 0x0F];
    if (delta != 0) {
      encoderAccum += (int16_t)(delta * ENC_INVERT);
    }
    encLastQuadrature = state;
  }

  processEncoderVolume(now);
}

static void resetEncoderState() {
  encoderAccum = 0;
  encoderDetentBase = 0;
  encLastQuadrature = readEncoderState();
  encLastStepMs = 0;
  encDetentLockoutUntilMs = 0;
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

static void beginSystemControlHid() {
  USB.disconnect();
  hidSystemLocalId = USB.registerHIDDevice(
      DESC_HID_SYSTEM_CONTROL, sizeof(DESC_HID_SYSTEM_CONTROL), 12, 0);
  USB.connect();
}

static void sendSystemControl(uint8_t value) {
  if (hidSystemLocalId == 0) return;
  uint8_t rid = USB.findHIDReportID(hidSystemLocalId);
  uint8_t report = value;
  CoreMutex m(&USB.mutex);
  tud_task();
  if (USB.HIDReady()) {
    tud_hid_report(rid, &report, sizeof(report));
  }
  tud_task();
}

static void executePowerHid(uint8_t kind) {
  uint16_t consumer = 0;
  uint8_t sys = 0;
  if (kind == POWER_SHUTDOWN) {
    consumer = KEY_POWER;
    sys = 1;
  } else if (kind == POWER_REBOOT) {
    consumer = KEY_RESET;
  } else if (kind == POWER_SLEEP) {
    consumer = KEY_SLEEP;
    sys = 2;
  } else {
    return;
  }

  if (consumer != 0) {
    Keyboard.consumerPress(consumer);
    delay(50);
    Keyboard.consumerRelease();
  }
  if (sys != 0) {
    sendSystemControl(sys);
    delay(50);
    sendSystemControl(0);
  }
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
        dataStr = plus + 1;
      }
      if (strcmp(dataStr, "Enter") == 0) step->payload.keyData.key = KEY_RETURN;
      else if (strcmp(dataStr, "Esc") == 0) step->payload.keyData.key = KEY_ESC;
      else if (strcmp(dataStr, "Space") == 0) step->payload.keyData.key = ' ';
      else if (strcmp(dataStr, "NumPad0") == 0 || strcmp(dataStr, "NumberPad0") == 0) step->payload.keyData.key = KEY_KP_0;
      else if (strcmp(dataStr, "NumPad1") == 0 || strcmp(dataStr, "NumberPad1") == 0) step->payload.keyData.key = KEY_KP_1;
      else if (strcmp(dataStr, "NumPad2") == 0 || strcmp(dataStr, "NumberPad2") == 0) step->payload.keyData.key = KEY_KP_2;
      else if (strcmp(dataStr, "NumPad3") == 0 || strcmp(dataStr, "NumberPad3") == 0) step->payload.keyData.key = KEY_KP_3;
      else if (strcmp(dataStr, "NumPad4") == 0 || strcmp(dataStr, "NumberPad4") == 0) step->payload.keyData.key = KEY_KP_4;
      else if (strcmp(dataStr, "NumPad5") == 0 || strcmp(dataStr, "NumberPad5") == 0) step->payload.keyData.key = KEY_KP_5;
      else if (strcmp(dataStr, "NumPad6") == 0 || strcmp(dataStr, "NumberPad6") == 0) step->payload.keyData.key = KEY_KP_6;
      else if (strcmp(dataStr, "NumPad7") == 0 || strcmp(dataStr, "NumberPad7") == 0) step->payload.keyData.key = KEY_KP_7;
      else if (strcmp(dataStr, "NumPad8") == 0 || strcmp(dataStr, "NumberPad8") == 0) step->payload.keyData.key = KEY_KP_8;
      else if (strcmp(dataStr, "NumPad9") == 0 || strcmp(dataStr, "NumberPad9") == 0) step->payload.keyData.key = KEY_KP_9;
      else if (strcmp(dataStr, "NumPadDot") == 0 || strcmp(dataStr, "NumberPadDecimal") == 0) step->payload.keyData.key = KEY_KP_DOT;
      else if (strcmp(dataStr, "NumPadAdd") == 0 || strcmp(dataStr, "NumberPadAdd") == 0) step->payload.keyData.key = KEY_KP_PLUS;
      else if (strcmp(dataStr, "NumPadSubtract") == 0 || strcmp(dataStr, "NumberPadSubtract") == 0) step->payload.keyData.key = KEY_KP_MINUS;
      else if (strcmp(dataStr, "NumPadMultiply") == 0 || strcmp(dataStr, "NumberPadMultiply") == 0) step->payload.keyData.key = KEY_KP_ASTERISK;
      else if (strcmp(dataStr, "NumPadDivide") == 0 || strcmp(dataStr, "NumberPadDivide") == 0) step->payload.keyData.key = KEY_KP_SLASH;
      else if (strcmp(dataStr, "NumPadEnter") == 0 || strcmp(dataStr, "NumberPadEnter") == 0) step->payload.keyData.key = KEY_KP_ENTER;
      else if (strcmp(dataStr, "HankakuZenkaku") == 0 || strcmp(dataStr, "Kanji") == 0) step->payload.keyData.key = KEY_HANKAKU_ZENKAKU;
      else if (strcmp(dataStr, "F1") == 0) step->payload.keyData.key = KEY_F1;
      else if (strcmp(dataStr, "F2") == 0) step->payload.keyData.key = KEY_F2;
      else if (strcmp(dataStr, "F3") == 0) step->payload.keyData.key = KEY_F3;
      else if (strcmp(dataStr, "F4") == 0) step->payload.keyData.key = KEY_F4;
      else if (strcmp(dataStr, "F5") == 0) step->payload.keyData.key = KEY_F5;
      else if (strcmp(dataStr, "F6") == 0) step->payload.keyData.key = KEY_F6;
      else if (strcmp(dataStr, "F7") == 0) step->payload.keyData.key = KEY_F7;
      else if (strcmp(dataStr, "F8") == 0) step->payload.keyData.key = KEY_F8;
      else if (strcmp(dataStr, "F9") == 0) step->payload.keyData.key = KEY_F9;
      else if (strcmp(dataStr, "F10") == 0) step->payload.keyData.key = KEY_F10;
      else if (strcmp(dataStr, "F11") == 0) step->payload.keyData.key = KEY_F11;
      else if (strcmp(dataStr, "F12") == 0) step->payload.keyData.key = KEY_F12;
      else if (strcmp(dataStr, "NONE") == 0) step->payload.keyData.key = 0;
      else if (dataStr[0] != '\0') step->payload.keyData.key = dataStr[0];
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
    Serial.println(encoderDetentBase);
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
  beginSystemControlHid();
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
  pollEncoder(currentTime);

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

  // 同時押し (Type 2)
  for (int i = 0; i < config.patternCount; i++) {
    PatternConfig* pat = &config.patterns[i];
    if (pat->stepCount == 0 || pat->triggerType != 2) continue;

    int btnIdx1 = pat->param1 - 1;
    int btnIdx2 = pat->param2 - 1;
    if (btnIdx1 < 0 || btnIdx1 > 4 || btnIdx2 < 0 || btnIdx2 > 4 || btnIdx1 == btnIdx2) continue;

    if (pBtns[btnIdx1].isPressed && pBtns[btnIdx2].isPressed) {
      unsigned long tDiff = (pBtns[btnIdx1].lastToggleTime > pBtns[btnIdx2].lastToggleTime)
        ? (pBtns[btnIdx1].lastToggleTime - pBtns[btnIdx2].lastToggleTime)
        : (pBtns[btnIdx2].lastToggleTime - pBtns[btnIdx1].lastToggleTime);

      if (!pBtns[btnIdx1].isDownReported && !pBtns[btnIdx2].isDownReported && tDiff <= SIMUL_WINDOW) {
        pBtns[btnIdx1].isDownReported = true;
        pBtns[btnIdx2].isDownReported = true;
        pBtns[btnIdx1].isActiveSimul = true;
        pBtns[btnIdx2].isActiveSimul = true;
        pBtns[btnIdx1].longPressTriggered = true;
        pBtns[btnIdx2].longPressTriggered = true;
        pBtns[btnIdx1].waitingSecondClick = false;
        pBtns[btnIdx2].waitingSecondClick = false;
        firePatternWithFeedback(i, btnIdx1, btnIdx2, true);
      }
    }
  }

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
