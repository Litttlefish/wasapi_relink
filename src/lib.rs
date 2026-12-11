use flexi_logger::*;
use log::*;
use rtrb::{Consumer, Producer, RingBuffer};
use serde::*;
use std::cell::{Cell, OnceCell, UnsafeCell};
use std::collections::HashMap;
use std::ffi::c_void;
use std::mem::DropGuard;
use std::num::NonZero;
use std::path::Path;
use std::slice::from_raw_parts_mut;
use std::sync::{LazyLock, OnceLock, atomic::*};

use windows::{
    Win32::{
        Foundation::*,
        Media::Audio::*,
        System::Com::{StructuredStorage::*, *},
        System::LibraryLoader::*,
        System::Threading::*,
    },
    core::{Result as WinResult, *},
};

static LOGGER_HANDLE: OnceLock<LoggerHandle> = OnceLock::new();

#[repr(transparent)]
struct ThisIsSync<T>(T); // safety.md
unsafe impl<T> Send for ThisIsSync<T> {}
unsafe impl<T> Sync for ThisIsSync<T> {}
impl<T> std::ops::Deref for ThisIsSync<T> {
    type Target = T;
    fn deref(&self) -> &Self::Target {
        &self.0
    }
}
macro_rules! sync {
    (:$inner:ty) => {
        ThisIsSync<$inner>
    };
    ($inner:expr) => {
        ThisIsSync($inner)
    };
}

const PROPERTY: AudioClientProperties = const {
    let mut prop: AudioClientProperties = unsafe { std::mem::zeroed() };
    prop.cbSize = size_of::<AudioClientProperties>() as u32;
    prop.Options = AUDCLNT_STREAMOPTIONS_RAW;
    prop
};

link!("ntdll.dll" "system" fn NtCreateThreadEx(handle: *mut HANDLE, access: THREAD_ACCESS_RIGHTS, objattrib: *mut c_void, process: HANDLE, routine: *mut (), args: *mut c_void, create_flags: u32, zero_bits: usize, stack_size: usize, max_stack_size: usize, attrib_list: *mut c_void) -> NTSTATUS);
link!("MMDevAPI.dll" "system" fn DllGetClassObject(rclsid: *const GUID, riid: *const GUID, ppv: *mut *mut c_void) -> HRESULT);

#[derive(Debug, Default, Deserialize, PartialEq, Eq, Clone, Copy)]
enum ConfigLogLevel {
    Trace,
    Debug,
    #[default]
    Info,
    Warn,
    Error,
    Never,
}

impl From<ConfigLogLevel> for LevelFilter {
    fn from(value: ConfigLogLevel) -> Self {
        match value {
            ConfigLogLevel::Trace => Self::Trace,
            ConfigLogLevel::Debug => Self::Debug,
            ConfigLogLevel::Info => Self::Info,
            ConfigLogLevel::Warn => Self::Warn,
            ConfigLogLevel::Error => Self::Error,
            ConfigLogLevel::Never => Self::Off,
        }
    }
}

#[derive(Debug, Default)]
enum ConfigSource {
    #[default]
    Success,
    NoParse(toml::de::Error),
    NoFile,
}

#[derive(Debug, Deserialize, Default)]
#[serde(default)]
struct RedirectConfig {
    log_path: Option<Box<Path>>,
    log_level: ConfigLogLevel,
    only_log_stdout: bool,
    playback: ClientConfig,
    capture: ClientConfig,
    #[serde(skip)]
    source: ConfigSource,
}
impl RedirectConfig {
    fn load() -> Self {
        std::fs::read_to_string("redirect_config.toml").map_or_else(
            |_| Self::new_with_source(ConfigSource::NoFile),
            |str| {
                toml::from_str::<RedirectConfig>(&str)
                    .unwrap_or_else(|e| Self::new_with_source(ConfigSource::NoParse(e)))
            },
        )
    }
    fn new_with_source(source: ConfigSource) -> Self {
        Self {
            source,
            ..Self::default()
        }
    }
    #[inline]
    fn get(&self, dataflow: DeviceDataFlow) -> &ClientConfig {
        match dataflow {
            DeviceDataFlow::Capture => &self.capture,
            DeviceDataFlow::Playback => &self.playback,
        }
    }
}

#[derive(Debug, Deserialize, Default)]
#[serde(default)]
struct ClientConfig {
    target_period_hus: u32,
    ring_buffer_len: HashMap<u32, NonZero<u32>>,
    target_buffer_len: HashMap<u32, NonZero<u32>>,
    compat_buffer_dur_hns: HashMap<u32, i64>,
    force_period: bool,
    period_offset: i32,
    mode: Option<ClientMode>,
    raw: bool,
}
impl ClientConfig {
    fn target_buf_len(&self, info: &Shared3Info) -> Option<u32> {
        self.target_buffer_len
            .get(&info.samplerate)
            .map(|l| l.get().next_multiple_of(info.fundamental))
    }
    fn ring_buf_len(&self, info: &Shared3Info) -> Option<u32> {
        self.ring_buffer_len.get(&info.samplerate).map(|l| {
            info.current_period
                .max(l.get().next_multiple_of(info.fundamental))
        })
    }
    fn compat_buf_len(&self, sample_rate: u32) -> Option<i64> {
        self.compat_buffer_dur_hns.get(&sample_rate).copied()
    }
}

#[derive(Debug, Deserialize, Default, PartialEq, Eq)]
enum ClientMode {
    #[default]
    Normal,
    Compat,
    Ringbuf,
    Bypass,
}

#[derive(Clone, Copy)]
enum AudioAlign {
    Pow2(usize),
    Normal(usize),
}
impl AudioAlign {
    fn new(align: u16) -> Self {
        if align.is_power_of_two() {
            Self::Pow2(align.trailing_zeros() as usize)
        } else {
            Self::Normal(align as usize)
        }
    }
    #[inline(always)]
    fn bytes_to_frames(&self, bytes: usize) -> usize {
        match self {
            Self::Pow2(shift) => bytes >> *shift,
            Self::Normal(align) => bytes / *align,
        }
    }
    #[inline(always)]
    fn frames_to_bytes(&self, frames: usize) -> usize {
        match self {
            Self::Pow2(shift) => frames << *shift,
            Self::Normal(align) => frames * *align,
        }
    }
}

macro_rules! trace_tagged {
    (@$self:ident, $($arg:tt)+) => { trace_tagged!($self.info.tag, $($arg)+) };
    ($tag:expr, $($arg:tt)+) => { trace!(target: $tag.as_ref(), $($arg)+) };
}
macro_rules! debug_tagged {
    (@$self:ident, $($arg:tt)+) => { debug_tagged!($self.info.tag, $($arg)+) };
    ($tag:expr, $($arg:tt)+) => { debug!(target: $tag.as_ref(), $($arg)+) };
}
macro_rules! info_tagged {
    (@$self:ident, $($arg:tt)+) => { info_tagged!($self.info.tag, $($arg)+) };
    ($tag:expr, $($arg:tt)+) => { info!(target: $tag.as_ref(), $($arg)+) };
}
macro_rules! warn_tagged {
    (@$self:ident, $($arg:tt)+) => { warn_tagged!($self.info.tag, $($arg)+) };
    ($tag:expr, $($arg:tt)+) => { warn!(target: $tag.as_ref(), $($arg)+) };
}
macro_rules! error_tagged {
    (@$self:ident, $($arg:tt)+) => { error_tagged!($self.info.tag, $($arg)+) };
    ($tag:expr, $($arg:tt)+) => { error!(target: $tag.as_ref(), $($arg)+) };
}

static CONFIG: LazyLock<RedirectConfig> = LazyLock::new(RedirectConfig::load);

static CLIENT_ID: (AtomicU16, AtomicU16) = (AtomicU16::new(0), AtomicU16::new(0));

const KEYWORDS: &[&str] = &["[GAME]", "[SK]"];

macro_rules! impl_boilerplate {
    (IAudioClient) => {
        fn GetDevicePeriod(
            &self,
            phnsdefaultdeviceperiod: *mut i64,
            phnsminimumdeviceperiod: *mut i64,
        ) -> WinResult<()> {
            let mut periods = [0; 2];
            unsafe {
                self.inner
                    .GetDevicePeriod(Some(&mut periods[0]), Some(&mut periods[1]))?
            }
            if self.info.config.force_period {
                let pformat = unsafe {
                    DropGuard::new(self.inner.GetMixFormat()?, |pf| {
                        CoTaskMemFree(Some(pf.cast()))
                    })
                };
                let info = Shared3Info::calc(&self.inner, *pformat, self.info.config, None)?;
                periods[0] = calculate_period(
                    info.samplerate,
                    info.current_period.saturating_add_signed(
                        self.info
                            .config
                            .period_offset
                            .saturating_mul(info.fundamental as i32),
                    ),
                )
                .max(periods[1])
            }
            info_tagged!(@self, "GetDevicePeriod called, default period = {} * 100ns, min period = {} * 100ns", periods[0], periods[1]);
            if let Some(phnsdefaultdeviceperiod) = unsafe { phnsdefaultdeviceperiod.as_mut() } {
                *phnsdefaultdeviceperiod = periods[0]
            }
            if let Some(phnsminimumdeviceperiod) = unsafe { phnsminimumdeviceperiod.as_mut() } {
                *phnsminimumdeviceperiod = periods[1]
            }
            // just assume no one will be silly here
            Ok(())
        }
        fn GetMixFormat(&self) -> WinResult<*mut WAVEFORMATEX> {
            info_tagged!(@self, "GetMixFormat called");
            unsafe { self.inner.GetMixFormat() }
        }
        fn IsFormatSupported(
            &self,
            sharemode: AUDCLNT_SHAREMODE,
            pformat: *const WAVEFORMATEX,
            ppclosestmatch: *mut *mut WAVEFORMATEX,
        ) -> HRESULT {
            debug_tagged!(@self, "IsFormatSupported called");
            unsafe {
                self.inner
                    .IsFormatSupported(sharemode, pformat, Some(ppclosestmatch))
            }
        }
        fn GetStreamLatency(&self) -> WinResult<i64> {
            info_tagged!(@self, "GetStreamLatency called");
            unsafe { self.inner.GetStreamLatency() }
        }
    };
    (IAudioClient2, $struct:ty) =>
    {
        impl IAudioClient2_Impl for $struct {
            fn IsOffloadCapable(&self, category: AUDIO_STREAM_CATEGORY) -> WinResult<BOOL> {
                info_tagged!(@self, "IsOffloadCapable called");
                unsafe { self.inner.IsOffloadCapable(category) }
            }
            fn GetBufferSizeLimits(
                &self,
                pformat: *const WAVEFORMATEX,
                beventdriven: BOOL,
                phnsminbufferduration: *mut i64,
                phnsmaxbufferduration: *mut i64,
            ) -> WinResult<()> {
                info_tagged!(@self, "GetBufferSizeLimits called");
                unsafe {
                    self.inner.GetBufferSizeLimits(
                        pformat,
                        beventdriven.into(),
                        phnsminbufferduration,
                        phnsmaxbufferduration,
                    )
                }
            }
            fn SetClientProperties(&self, pproperties: *const AudioClientProperties) -> WinResult<()> {
                if self.info.parameters.get().is_some() {
                    warn_tagged!(@self, "SetClientProperties called after init");
                    unsafe { self.inner.SetClientProperties(pproperties) }
                } else if pproperties.is_null() {
                    match (self.info.config.raw, self.info.modified_prop.get()) {
                        (true, prop) => unsafe {
                            info_tagged!(@self, "Applying raw flag");
                            self.inner
                                .SetClientProperties(&prop.map_or(PROPERTY, |mut f| {
                                    f.Options |= AUDCLNT_STREAMOPTIONS_RAW;
                                    f
                                }))
                        },
                        (false, Some(prop)) => unsafe { self.inner.SetClientProperties(&prop) },
                        (false, None) => Ok(()),
                    }
                } else {
                    info_tagged!(@self, "SetClientProperties called");
                    self.info.modified_prop.set(Some(unsafe { *pproperties }));
                    Ok(())
                }
            }
        }
    };
    (IAudioClient3)=> {
        fn GetSharedModeEnginePeriod(
            &self,
            pformat: *const WAVEFORMATEX,
            pdefaultperiodinframes: *mut u32,
            pfundamentalperiodinframes: *mut u32,
            pminperiodinframes: *mut u32,
            pmaxperiodinframes: *mut u32,
        ) -> WinResult<()> {
            info_tagged!(@self, "GetSharedModeEnginePeriod called");
            unsafe {
                self.inner.GetSharedModeEnginePeriod(
                    pformat,
                    pdefaultperiodinframes,
                    pfundamentalperiodinframes,
                    pminperiodinframes,
                    pmaxperiodinframes,
                )
            }
        }
        fn GetCurrentSharedModeEnginePeriod(
            &self,
            ppformat: *mut *mut WAVEFORMATEX,
            pcurrentperiodinframes: *mut u32,
        ) -> WinResult<()> {
            info_tagged!(@self, "GetCurrentSharedModeEnginePeriod called");
            unsafe {
                self.inner
                    .GetCurrentSharedModeEnginePeriod(ppformat, pcurrentperiodinframes)
            }
        }
    }
}

macro_rules! drop_boilerplate {
    ($struct:ty) => {
        impl Drop for $struct {
            fn drop(&mut self) {
                debug_tagged!(@self, "Client dropped")
            }
        }
    };
}

unsafe fn check_thread() -> bool {
    unsafe {
        let name = GetThreadDescription(GetCurrentThread());
        let result = if let Ok(thread_desc) = name
            && let Ok(name) = thread_desc.to_string()
            && KEYWORDS.iter().any(|keyword| name.contains(keyword))
        {
            trace!("Skipping SpecialK calls, thread name: {name}");
            true
        } else {
            false
        };
        HLOCAL(name.unwrap_or_default().as_ptr().cast()).free();
        result
    }
}

static mut ACTIVATE: Option<
    unsafe extern "system" fn(
        *mut c_void,
        *const GUID,
        CLSCTX,
        *const PROPVARIANT,
        *mut *mut c_void,
    ) -> HRESULT,
> = None;
unsafe extern "system" fn hooked_activate(
    this: *mut c_void,
    riid: *const GUID,
    dwclsctx: CLSCTX,
    pactivationparams: *const PROPVARIANT,
    ppinterface: *mut *mut c_void,
) -> HRESULT {
    unsafe {
        let orig = ACTIVATE.unwrap_unchecked();
        if check_thread() {
            return orig(this, riid, dwclsctx, pactivationparams, ppinterface);
        }
        let iid = *riid;
        info!("Device::Activate called, iid: {iid:?}");
        let this_ref = IMMDevice::from_raw_borrowed(&this).unwrap_unchecked();
        match iid {
            IAudioClient::IID | IAudioClient2::IID | IAudioClient3::IID => {
                let spawn_client = || -> WinResult<IAudioClient3> {
                    let mut result = std::ptr::null_mut();
                    orig(
                        this,
                        &IAudioClient3::IID,
                        dwclsctx,
                        pactivationparams,
                        &raw mut result,
                    )
                    .and_then(|| Ok(IAudioClient3::from_raw(result)))
                };
                (|| -> WinResult<IAudioClient3> {
                    let inner = spawn_client()?;
                    let dataflow = this_ref.cast::<IMMEndpoint>()?.GetDataFlow()?.into();
                    let config = CONFIG.get(dataflow);
                    let (flow, counter) = match dataflow {
                        DeviceDataFlow::Playback => ("playback", &CLIENT_ID.0),
                        DeviceDataFlow::Capture => ("capture", &CLIENT_ID.1),
                    };
                    let mode = config.mode.as_ref().unwrap_or(match dataflow {
                        DeviceDataFlow::Playback => &ClientMode::Normal,
                        DeviceDataFlow::Capture => &ClientMode::Bypass,
                    });
                    let tag = format!(
                        "{flow}-{}::{}",
                        counter.fetch_add(1, Ordering::Relaxed),
                        match mode {
                            ClientMode::Normal => "normal",
                            ClientMode::Compat => "compat",
                            ClientMode::Ringbuf => "ringbuf",
                            ClientMode::Bypass => "bypass",
                        }
                    );
                    info_tagged!(tag, "Client created");
                    let info = RedirectClientInfo::new(config, tag.into());
                    Ok(match mode {
                        ClientMode::Normal => RedirectAudioClient::new(inner, info).into(),
                        ClientMode::Compat if dataflow == DeviceDataFlow::Playback => {
                            RedirectCompatAudioClient::new(inner, spawn_client()?, info).into()
                        }
                        ClientMode::Ringbuf if dataflow == DeviceDataFlow::Playback => {
                            RedirectRingbufAudioClient::new(inner, info).into()
                        }
                        ClientMode::Bypass => inner,
                        _ => {
                            warn_tagged!(
                                info.tag,
                                "Capture clients don't work with compat/ringbuf mode, bypassing"
                            );
                            inner
                        }
                    })
                })()
                .map_or_else(|e| e.code(), |proxy| proxy.query(riid, ppinterface))
            }
            _ => orig(this, riid, dwclsctx, pactivationparams, ppinterface),
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum DeviceDataFlow {
    Capture,
    Playback,
}
impl From<EDataFlow> for DeviceDataFlow {
    fn from(value: EDataFlow) -> Self {
        match value.0 {
            0 => Self::Playback,
            1 => Self::Capture,
            _ => unreachable!(),
        }
    }
}

const fn calculate_buffer(sample_rate: u32, fundamental: u32, target: u32) -> u32 {
    sample_rate * target / 10000 / fundamental * fundamental
}

const fn calculate_period(sample_rate: u32, buffer_len: u32) -> i64 {
    (buffer_len * 100000 / (sample_rate / 100)) as i64
}

struct Shared3Info {
    current_period: u32,
    samplerate: u32,
    fundamental: u32,
}
impl Shared3Info {
    fn calc(
        inner: &IAudioClient3,
        format: *const WAVEFORMATEX,
        config: &ClientConfig,
        tag: Option<&str>,
    ) -> WinResult<Self> {
        let mut periods = [0; 4];
        let samplerate = unsafe { *format }.nSamplesPerSec;
        unsafe {
            inner.GetSharedModeEnginePeriod(
                format,
                &mut periods[0],
                &mut periods[1],
                &mut periods[2],
                &mut periods[3],
            )?
        };
        let current_period = if config.target_period_hus != 0 {
            calculate_buffer(samplerate, periods[1], config.target_period_hus)
                .clamp(periods[2], periods[3])
        } else {
            periods[2]
        };
        tag.inspect(|tag|info_tagged!(
                tag,
                "Period: Current = {current_period}, Min = {}, Max = {}, Fundamental = {}, Samplerate = {samplerate} Hz",
                periods[2],
                periods[3],
                periods[1]
            ));
        Ok(Self {
            current_period,
            samplerate,
            fundamental: periods[1],
        })
    }
}

struct RedirectClientInfo {
    parameters: OnceCell<Shared3Info>,
    modified_prop: Cell<Option<AudioClientProperties>>,
    config: &'static ClientConfig,
    tag: Box<str>,
}
impl RedirectClientInfo {
    fn new(config: &'static ClientConfig, tag: Box<str>) -> Self {
        Self {
            parameters: OnceCell::new(),
            modified_prop: None.into(),
            config,
            tag,
        }
    }
    fn init(&self, format: *const WAVEFORMATEX, inner: &IAudioClient3) -> WinResult<&Shared3Info> {
        let i = Shared3Info::calc(inner, format, self.config, Some(&self.tag))?;
        Ok(self.parameters.get_or_init(|| i))
    }
}
unsafe impl Sync for RedirectClientInfo {}

#[implement(IAudioClient3)]
struct RedirectAudioClient {
    inner: sync!(:IAudioClient3),
    info: RedirectClientInfo,
}
impl RedirectAudioClient {
    fn new(inner: IAudioClient3, info: RedirectClientInfo) -> Self {
        Self {
            inner: sync!(inner),
            info,
        }
    }
}
impl IAudioClient_Impl for RedirectAudioClient_Impl {
    impl_boilerplate!(IAudioClient);
    fn Initialize(
        &self,
        sharemode: AUDCLNT_SHAREMODE,
        streamflags: u32,
        hnsbufferduration: i64,
        hnsperiodicity: i64,
        pformat: *const WAVEFORMATEX,
        audiosessionguid: *const GUID,
    ) -> WinResult<()> {
        if sharemode == AUDCLNT_SHAREMODE_EXCLUSIVE {
            warn_tagged!(@self, "Bypassing exclusive");
        } else {
            if streamflags & AUDCLNT_STREAMFLAGS_LOOPBACK == 0 {
                info_tagged!(
                    @self,
                    "Initialize -> redirecting, original dur = {hnsbufferduration} * 100ns"
                );
                return self.InitializeSharedAudioStream(streamflags, 0, pformat, audiosessionguid);
            } else {
                warn_tagged!(@self, "Bypassing loopback");
            }
        }
        self.SetClientProperties(std::ptr::null())?;
        unsafe {
            self.inner.Initialize(
                sharemode,
                streamflags,
                hnsbufferduration,
                hnsperiodicity,
                pformat,
                Some(audiosessionguid),
            )
        }
    }

    fn GetBufferSize(&self) -> WinResult<u32> {
        if let Some(param) = self.info.parameters.get() {
            let real_size = unsafe { self.inner.GetBufferSize()? };
            let buf = self
                .info
                .config
                .target_buf_len(param)
                .map_or(real_size, |len| len.clamp(param.current_period, real_size));
            info_tagged!(@self, "GetBufferSize called, buffer length: {buf}");
            Ok(buf)
        } else {
            unsafe { self.inner.GetBufferSize() }
        }
    }

    fn GetCurrentPadding(&self) -> WinResult<u32> {
        trace_tagged!(@self, "GetCurrentPadding called");
        unsafe { self.inner.GetCurrentPadding() }
    }

    fn Start(&self) -> WinResult<()> {
        info_tagged!(@self, "Start called");
        unsafe { self.inner.Start() }
    }

    fn Stop(&self) -> WinResult<()> {
        info_tagged!(@self, "Stop called");
        unsafe { self.inner.Stop() }
    }

    fn Reset(&self) -> WinResult<()> {
        info_tagged!(@self, "Reset called");
        unsafe { self.inner.Reset() }
    }

    fn SetEventHandle(&self, eventhandle: HANDLE) -> WinResult<()> {
        info_tagged!(@self, "SetEventHandle called");
        unsafe { self.inner.SetEventHandle(eventhandle) }
    }

    fn GetService(&self, riid: *const GUID, ppv: *mut *mut c_void) -> WinResult<()> {
        debug_tagged!(@self, "GetService called, iid: {:?}", unsafe { *riid });
        unsafe {
            (self.inner.cast::<IAudioClient>()?.vtable().GetService)(self.inner.as_raw(), riid, ppv)
                .ok()
        }
    }
}

impl_boilerplate!(IAudioClient2, RedirectAudioClient_Impl);

impl IAudioClient3_Impl for RedirectAudioClient_Impl {
    impl_boilerplate!(IAudioClient3);
    fn InitializeSharedAudioStream(
        &self,
        streamflags: u32,
        periodinframes: u32,
        pformat: *const WAVEFORMATEX,
        audiosessionguid: *const GUID,
    ) -> WinResult<()> {
        if periodinframes != 0 {
            info_tagged!(
                @self,
                "InitializeSharedAudioStream -> replacing period, current period: {periodinframes}"
            );
        }
        self.SetClientProperties(std::ptr::null())?;
        unsafe {
            self.inner.InitializeSharedAudioStream(
                streamflags & AUDCLNT_STREAMFLAGS_EVENTCALLBACK,
                self.info.init(pformat, &self.inner)?.current_period,
                pformat,
                Some(audiosessionguid),
            )
        }
    }
}

drop_boilerplate!(RedirectAudioClient);

#[implement(IAudioClient3)]
struct RedirectCompatAudioClient {
    inner: sync!(:IAudioClient3),
    hooker: sync!(:IAudioClient3),
    info: RedirectClientInfo,
    outer: sync!(:OnceCell<IAudioRenderClient>),
    align: sync!(:Cell<u16>),
}

impl RedirectCompatAudioClient {
    fn new(inner: IAudioClient3, hooker: IAudioClient3, info: RedirectClientInfo) -> Self {
        Self {
            inner: sync!(inner),
            hooker: sync!(hooker),
            info,
            outer: sync!(OnceCell::new()),
            align: sync!(0.into()),
        }
    }
}
impl IAudioClient_Impl for RedirectCompatAudioClient_Impl {
    impl_boilerplate!(IAudioClient);
    fn Initialize(
        &self,
        sharemode: AUDCLNT_SHAREMODE,
        streamflags: u32,
        hnsbufferduration: i64,
        hnsperiodicity: i64,
        pformat: *const WAVEFORMATEX,
        audiosessionguid: *const GUID,
    ) -> WinResult<()> {
        if sharemode == AUDCLNT_SHAREMODE_EXCLUSIVE {
            warn_tagged!(@self, "Rejected exclusive init");
            AUDCLNT_E_EXCLUSIVE_MODE_NOT_ALLOWED.ok()
        } else {
            self.SetClientProperties(std::ptr::null())?;
            if streamflags & AUDCLNT_STREAMFLAGS_LOOPBACK == 0 {
                let calculated_dur = self
                    .info
                    .config
                    .compat_buf_len(unsafe { *pformat }.nSamplesPerSec)
                    .unwrap_or_default();
                info_tagged!(
                    @self,
                    "Initialize -> setting hooker, original dur = {hnsbufferduration} * 100ns, Inner dur = {calculated_dur} * 100ns"
                );
                unsafe {
                    self.inner.Initialize(
                        sharemode,
                        streamflags,
                        calculated_dur,
                        hnsperiodicity,
                        pformat,
                        Some(audiosessionguid),
                    )?
                }
                self.InitializeSharedAudioStream(streamflags, 0, pformat, audiosessionguid)
            } else {
                warn_tagged!(@self, "Bypassing loopback");
                unsafe {
                    self.inner.Initialize(
                        sharemode,
                        streamflags,
                        hnsbufferduration,
                        hnsperiodicity,
                        pformat,
                        Some(audiosessionguid),
                    )
                }
            }
        }
    }

    fn GetBufferSize(&self) -> WinResult<u32> {
        let buf = unsafe { self.inner.GetBufferSize()? };
        info_tagged!(@self, "GetBufferSize called, buffer length: {buf}");
        Ok(buf)
    }

    fn GetCurrentPadding(&self) -> WinResult<u32> {
        trace_tagged!(@self, "GetCurrentPadding called");
        unsafe { self.inner.GetCurrentPadding() }
    }

    fn Start(&self) -> WinResult<()> {
        info_tagged!(@self, "Start called");
        if let Some(client) = self.outer.get() {
            let client: &RedirectCompatAudioRenderClient = unsafe { client.as_impl() };
            client.trick.set(false);
        }
        unsafe {
            _ = self.hooker.Start();
            self.inner.Start()
        }
    }

    fn Stop(&self) -> WinResult<()> {
        info_tagged!(@self, "Stop called");
        unsafe {
            _ = self.hooker.Stop();
            self.inner.Stop()
        }
    }

    fn Reset(&self) -> WinResult<()> {
        info_tagged!(@self, "Reset called");
        if let Some(client) = self.outer.get() {
            let client: &RedirectCompatAudioRenderClient = unsafe { client.as_impl() };
            client.trick.set(true);
        }
        unsafe {
            _ = self.hooker.Reset();
            self.inner.Reset()
        }
    }

    fn SetEventHandle(&self, eventhandle: HANDLE) -> WinResult<()> {
        info_tagged!(@self, "SetEventHandle called");
        unsafe { self.inner.SetEventHandle(eventhandle) }
    }

    fn GetService(&self, riid: *const GUID, ppv: *mut *mut c_void) -> WinResult<()> {
        let iid = unsafe { *riid };
        debug_tagged!(@self, "GetService called, iid: {iid:?}");
        match iid {
            IAudioRenderClient::IID if let Some(param) = self.info.parameters.get() => {
                if let Some(client) = self.outer.get() {
                    unsafe { client.query(riid, ppv).ok() }
                } else {
                    let hooker_buffer_len = match (
                        unsafe { self.hooker.GetBufferSize().ok() },
                        self.info.config.target_buf_len(param),
                    ) {
                        (None, None) => param.current_period + param.fundamental,
                        (None, Some(len)) => {
                            len.clamp(param.current_period, unsafe { self.inner.GetBufferSize()? })
                        }
                        (Some(hooker_buf), None) => hooker_buf,
                        (Some(hooker_buf), Some(len)) => {
                            len.clamp(param.current_period, hooker_buf)
                        }
                    };
                    let inner_buffer_len = unsafe { self.inner.GetBufferSize()? };
                    let align = AudioAlign::new(self.align.get());
                    let service = IAudioRenderClient::from(RedirectCompatAudioRenderClient {
                        inner: sync!(unsafe { self.inner.GetService::<IAudioRenderClient>()? }),
                        trick_buffer: sync!(
                            vec![0; align.frames_to_bytes(inner_buffer_len as usize)]
                                .into_boxed_slice()
                                .into()
                        ),
                        trick: sync!(true.into()),
                        align,
                        buffer_len: (inner_buffer_len, hooker_buffer_len),
                        tag: format!("{}-client", self.info.tag).into(),
                    });
                    let ret = unsafe { service.query(riid, ppv).ok() };
                    _ = self.outer.set(service);
                    ret
                }
            }
            _ => unsafe {
                (self.inner.cast::<IAudioClient>()?.vtable().GetService)(
                    self.inner.as_raw(),
                    riid,
                    ppv,
                )
                .ok()
            },
        }
    }
}

impl_boilerplate!(IAudioClient2, RedirectCompatAudioClient_Impl);

impl IAudioClient3_Impl for RedirectCompatAudioClient_Impl {
    impl_boilerplate!(IAudioClient3);
    fn InitializeSharedAudioStream(
        &self,
        streamflags: u32,
        periodinframes: u32,
        pformat: *const WAVEFORMATEX,
        audiosessionguid: *const GUID,
    ) -> WinResult<()> {
        self.align.set(unsafe { (*pformat).nBlockAlign });
        unsafe {
            let (client, flag) = if periodinframes != 0 {
                info_tagged!(
                    @self,
                    "InitializeSharedAudioStream -> clamping prefill, original period: {periodinframes}"
                );
                self.SetClientProperties(std::ptr::null())?;
                (&self.inner, streamflags & AUDCLNT_STREAMFLAGS_EVENTCALLBACK)
            } else {
                (&self.hooker, 0)
            };
            client.InitializeSharedAudioStream(
                flag,
                self.info.init(pformat, &self.inner)?.current_period,
                pformat,
                Some(audiosessionguid),
            )
        }
    }
}
drop_boilerplate!(RedirectCompatAudioClient);

#[implement(IAudioRenderClient)]
struct RedirectCompatAudioRenderClient {
    inner: sync!(:IAudioRenderClient),
    trick_buffer: sync!(:UnsafeCell<Box<[u8]>>),
    trick: sync!(:Cell<bool>),
    align: AudioAlign,
    buffer_len: (u32, u32),
    tag: Box<str>,
}
impl RedirectCompatAudioRenderClient {
    #[inline(always)]
    fn apply_data(&self, len: u32, dwflags: u32) -> WinResult<()> {
        let read_len = self.align.frames_to_bytes(len as usize);
        unsafe {
            if dwflags != 2 {
                let slice_to_write = from_raw_parts_mut(self.inner.GetBuffer(len)?, read_len);
                let slice = &self.trick_buffer.as_ref_unchecked()[..read_len];
                slice_to_write.copy_from_slice(slice);
            }
            self.inner.ReleaseBuffer(len, dwflags)
        }
    }
}
impl IAudioRenderClient_Impl for RedirectCompatAudioRenderClient_Impl {
    fn GetBuffer(&self, numframesrequested: u32) -> WinResult<*mut u8> {
        if self.trick.get() {
            info_tagged!(
                self.tag,
                "GetBuffer called, requested: {numframesrequested}"
            );
            Ok(unsafe { self.trick_buffer.as_mut_unchecked().as_mut_ptr() })
        } else {
            unsafe { self.inner.GetBuffer(numframesrequested) }
        }
    }

    fn ReleaseBuffer(&self, numframeswritten: u32, dwflags: u32) -> WinResult<()> {
        if self.trick.get() {
            info_tagged!(
                self.tag,
                "ReleaseBuffer called, written: {numframeswritten}"
            );
            return if dwflags == 2 {
                if numframeswritten == self.buffer_len.0 {
                    info_tagged!(
                        self.tag,
                        "filling silent buffer, {} frames filled",
                        self.buffer_len.1
                    );
                    self.apply_data(self.buffer_len.1, dwflags)
                } else {
                    info_tagged!(self.tag, "already filled, discarding");
                    Ok(())
                }
            } else {
                self.apply_data(numframeswritten, dwflags)
            };
        }
        unsafe { self.inner.ReleaseBuffer(numframeswritten, dwflags) }
    }
}

#[implement(IAudioClient3)]
struct RedirectRingbufAudioClient {
    inner: sync!(:IAudioClient3),
    info: RedirectClientInfo,
    buffer: sync!(:Cell<u32>),
    align: sync!(:Cell<AudioAlign>),
    outer: sync!(:OnceCell<(IAudioRenderClient, IRtwqAsyncCallback)>),
    app_handle: sync!(:Cell<Option<HANDLE>>),
}

impl RedirectRingbufAudioClient {
    fn new(inner: IAudioClient3, info: RedirectClientInfo) -> Self {
        Self {
            inner: sync!(inner),
            info,
            buffer: sync!(0.into()),
            align: sync!(AudioAlign::new(0).into()),
            outer: sync!(OnceCell::new()),
            app_handle: sync!(Cell::new(Some(HANDLE::default()))),
        }
    }
}

impl IAudioClient_Impl for RedirectRingbufAudioClient_Impl {
    impl_boilerplate!(IAudioClient);
    fn Initialize(
        &self,
        sharemode: AUDCLNT_SHAREMODE,
        streamflags: u32,
        hnsbufferduration: i64,
        hnsperiodicity: i64,
        pformat: *const WAVEFORMATEX,
        audiosessionguid: *const GUID,
    ) -> WinResult<()> {
        if sharemode == AUDCLNT_SHAREMODE_EXCLUSIVE {
            warn_tagged!(@self, "Bypassing exclusive");
        } else {
            if streamflags & AUDCLNT_STREAMFLAGS_LOOPBACK == 0 {
                info_tagged!(
                    @self,
                    "Initialize -> adding ring buffer, original dur = {hnsbufferduration} * 100ns"
                );
                return self.InitializeSharedAudioStream(streamflags, 0, pformat, audiosessionguid);
            } else {
                warn_tagged!(@self, "Bypassing loopback");
            }
        }
        self.SetClientProperties(std::ptr::null())?;
        unsafe {
            self.inner.Initialize(
                sharemode,
                streamflags,
                hnsbufferduration,
                hnsperiodicity,
                pformat,
                Some(audiosessionguid),
            )
        }
    }

    fn GetBufferSize(&self) -> WinResult<u32> {
        if self.info.parameters.get().is_some() {
            let buf = self.buffer.get();
            info_tagged!(@self, "GetBufferSize called, buffer length: {buf}");
            Ok(buf)
        } else {
            unsafe { self.inner.GetBufferSize() }
        }
    }

    fn GetCurrentPadding(&self) -> WinResult<u32> {
        trace_tagged!(@self, "GetCurrentPadding called");
        if let Some((outer, _)) = self.outer.get() {
            let outer: &RedirectRingbufAudioRenderClient = unsafe { outer.as_impl() };
            let buf = unsafe { outer.buffer.as_ref_unchecked() };
            Ok(self.buffer.get() - self.align.get().bytes_to_frames(buf.slots()) as u32)
        } else {
            unsafe { self.inner.GetCurrentPadding() }
        }
    }

    fn Start(&self) -> WinResult<()> {
        info_tagged!(@self, "Start called");
        if let Some((outer, rthread)) = self.outer.get() {
            let outer: &RedirectRingbufAudioRenderClient = unsafe { outer.as_impl() };
            outer.trick.set(false);
            let thread: &RedirectRingbufThread = unsafe { rthread.as_impl() };
            thread.pause.store(0, Ordering::Release);
            if let Some(handle) = self.app_handle.take() {
                thread
                    .app_handle
                    .set((!handle.is_invalid()).then_some(handle));
                let result = unsafe { RtwqCreateAsyncResult(None, rthread, None)? };
                unsafe { RtwqPutWorkItem(thread.thread_id, 1, &result)? }
            }
        }
        unsafe { self.inner.Start() }
    }

    fn Stop(&self) -> WinResult<()> {
        info_tagged!(@self, "Stop called");
        if let Some((_, thread)) = self.outer.get() {
            let thread: &RedirectRingbufThread = unsafe { thread.as_impl() };
            if thread
                .pause
                .compare_exchange_weak(0, 2, Ordering::Release, Ordering::Acquire)
                .is_ok()
            {
                while thread.pause.load(Ordering::Acquire) == 2 {
                    std::hint::spin_loop();
                }
            }
        }
        unsafe { self.inner.Stop() }
    }

    fn Reset(&self) -> WinResult<()> {
        info_tagged!(@self, "Reset called");
        if let Some((outer, thread)) = self.outer.get() {
            let thread: &RedirectRingbufThread = unsafe { thread.as_impl() };
            let outer: &RedirectRingbufAudioRenderClient = unsafe { outer.as_impl() };
            _ = unsafe { (&mut *thread.buffer.get()).pop_partial_slice(&mut *outer.cache.get()) };
            outer.trick.set(true);
        }
        unsafe { self.inner.Reset() }
    }

    fn SetEventHandle(&self, eventhandle: HANDLE) -> WinResult<()> {
        info_tagged!(@self, "SetEventHandle called");
        if self.info.parameters.get().is_some() {
            self.app_handle.set(Some(eventhandle));
            Ok(())
        } else {
            unsafe { self.inner.SetEventHandle(eventhandle) }
        }
    }

    fn GetService(&self, riid: *const GUID, ppv: *mut *mut c_void) -> WinResult<()> {
        let iid = unsafe { *riid };
        debug_tagged!(@self, "GetService called, iid: {iid:?}");
        match iid {
            IAudioRenderClient::IID if let Some(param) = self.info.parameters.get() => {
                if let Some((client, _)) = self.outer.get() {
                    unsafe { client.query(riid, ppv).ok() }
                } else {
                    let align = self.align.get();
                    let buffer = align.frames_to_bytes(self.buffer.get() as usize);
                    let event_handle = unsafe { CreateEventW(None, false, false, None)? };
                    unsafe { self.inner.SetEventHandle(event_handle)? }
                    let (producer, consumer) = RingBuffer::new(buffer);
                    unsafe { RtwqStartup()? };
                    let mut ids = [0; 2];
                    unsafe { RtwqLockSharedWorkQueue(w!("Audio"), 1, &mut ids[0], &mut ids[1])? };
                    let buf_size = unsafe { self.inner.GetBufferSize()? };
                    info_tagged!(@self,"Creating thread");
                    let callback = RedirectRingbufThread {
                        buffer: sync!(consumer.into()),
                        client: sync!(self.inner.clone()),
                        inner: sync!(unsafe { self.inner.GetService::<IAudioRenderClient>()? }),
                        align,
                        real_len: self
                            .info
                            .config
                            .target_buf_len(param)
                            .map_or(buf_size, |len| len.clamp(param.current_period, buf_size)),
                        event: sync!(unsafe { Owned::new(event_handle) }),
                        app_handle: sync!(None.into()),
                        thread_id: ids[1],
                        tag: format!("{}-thread", self.info.tag).into(),
                        pause: 1.into(),
                    };
                    let client = IAudioRenderClient::from(RedirectRingbufAudioRenderClient {
                        buffer: sync!(producer.into()),
                        cache: sync!(vec![0u8; buffer].into_boxed_slice().into()),
                        align,
                        trick: sync!(true.into()),
                        tag: format!("{}-render", self.info.tag).into(),
                    });
                    let ret = unsafe { client.query(riid, ppv) }.ok();
                    _ = self.outer.set((client, callback.into()));
                    ret
                }
            }
            _ => unsafe {
                (self.inner.cast::<IAudioClient>()?.vtable().GetService)(
                    self.inner.as_raw(),
                    riid,
                    ppv,
                )
                .ok()
            },
        }
    }
}

impl_boilerplate!(IAudioClient2, RedirectRingbufAudioClient_Impl);

impl IAudioClient3_Impl for RedirectRingbufAudioClient_Impl {
    impl_boilerplate!(IAudioClient3);
    fn InitializeSharedAudioStream(
        &self,
        streamflags: u32,
        periodinframes: u32,
        pformat: *const WAVEFORMATEX,
        audiosessionguid: *const GUID,
    ) -> WinResult<()> {
        if periodinframes != 0 {
            info_tagged!(
                @self,
                "InitializeSharedAudioStream -> adding ring buffer, current period: {periodinframes}"
            );
        }
        self.SetClientProperties(std::ptr::null())?;
        unsafe {
            let param = self.info.init(pformat, &self.inner)?;
            self.buffer.set(
                self.info
                    .config
                    .ring_buf_len(param)
                    .unwrap_or_else(|| param.current_period * 10),
            );
            self.align.set(AudioAlign::new((*pformat).nBlockAlign));
            info_tagged!(@self, "{}", if streamflags & AUDCLNT_STREAMFLAGS_EVENTCALLBACK == 0 {"Injecting event flag"} else {"Enabling inverse mode"});
            self.inner.InitializeSharedAudioStream(
                AUDCLNT_STREAMFLAGS_EVENTCALLBACK,
                param.current_period,
                pformat,
                Some(audiosessionguid),
            )
        }
    }
}
drop_boilerplate!(RedirectRingbufAudioClient);

#[implement(IRtwqAsyncCallback)]
struct RedirectRingbufThread {
    buffer: sync!(:UnsafeCell<Consumer<u8>>),
    client: sync!(:IAudioClient3),
    inner: sync!(:IAudioRenderClient),
    align: AudioAlign,
    real_len: u32,
    event: sync!(:Owned<HANDLE>),
    app_handle: sync!(:Cell<Option<HANDLE>>),
    thread_id: u32,
    tag: Box<str>,
    pause: AtomicU8,
}
impl IRtwqAsyncCallback_Impl for RedirectRingbufThread_Impl {
    fn GetParameters(&self, _: *mut u32, pdwqueue: *mut u32) -> WinResult<()> {
        unsafe { *pdwqueue = self.thread_id }
        Ok(())
    }
    fn Invoke(&self, pasyncresult: Ref<IRtwqAsyncResult>) -> WinResult<()> {
        let buffer = unsafe { self.buffer.as_mut_unchecked() };
        if likely_stable::unlikely(buffer.is_abandoned()) {
            return Ok(());
        } else {
            unsafe { RtwqPutWaitingWorkItem(**self.event, 1, pasyncresult.as_ref(), None)? }
            match self.pause.load(Ordering::Acquire) {
                1 => return Ok(()),
                2 => {
                    self.pause.store(1, Ordering::Release);
                    return Ok(());
                }
                _ => (),
            }
        }
        let slots = buffer.slots();
        if slots == 0 {
            let pad = unsafe { self.client.GetCurrentPadding()? };
            if pad == 0 {
                warn_tagged!(self.tag, "buffer is empty, underflow may happen!")
            } else {
                debug_tagged!(self.tag, "mid-buffer empty, data in client buffer: {pad}")
            }
        } else {
            let read_len = self.align.bytes_to_frames(slots);
            let write_len = read_len
                .min((self.real_len - unsafe { self.client.GetCurrentPadding()? }) as usize);
            let slice = unsafe {
                from_raw_parts_mut(
                    self.inner.GetBuffer(write_len as u32)?,
                    self.align.frames_to_bytes(write_len),
                )
            };
            buffer
                .pop_entire_slice(slice)
                .unwrap_or_else(|e| error_tagged!(self.tag, "pop underflow! {e}"));
            unsafe { self.inner.ReleaseBuffer(write_len as u32, 0)? };
            debug_tagged!(
                self.tag,
                "data in mid-buffer: {read_len}, written: {write_len}"
            )
        }
        unsafe { self.app_handle.get().map_or(Ok(()), |h| SetEvent(h)) }
    }
}
impl Drop for RedirectRingbufThread {
    fn drop(&mut self) {
        unsafe {
            _ = RtwqUnlockWorkQueue(self.thread_id);
            _ = RtwqShutdown();
        }
        info_tagged!(self.tag, "Consumer dropped");
    }
}

#[implement(IAudioRenderClient)]
struct RedirectRingbufAudioRenderClient {
    buffer: sync!(:UnsafeCell<Producer<u8>>),
    cache: sync!(:UnsafeCell<Box<[u8]>>),
    align: AudioAlign,
    trick: sync!(:Cell<bool>),
    tag: Box<str>,
}
impl IAudioRenderClient_Impl for RedirectRingbufAudioRenderClient_Impl {
    fn GetBuffer(&self, numframesrequested: u32) -> WinResult<*mut u8> {
        if self.trick.get() {
            info_tagged!(
                self.tag,
                "GetBuffer called, requested: {numframesrequested}"
            );
        } else {
            trace_tagged!(
                self.tag,
                "GetBuffer called, requested: {numframesrequested}"
            );
        }
        Ok(unsafe { self.cache.as_mut_unchecked().as_mut_ptr() })
    }
    fn ReleaseBuffer(&self, numframeswritten: u32, dwflags: u32) -> WinResult<()> {
        if numframeswritten == 0 {
            return Ok(());
        }
        if self.trick.get() {
            info_tagged!(
                self.tag,
                "ReleaseBuffer called, written: {numframeswritten}"
            );
            if dwflags == 2 {
                info_tagged!(self.tag, "discarding silent data");
                return Ok(());
            }
        }
        unsafe {
            let buffer = self.buffer.as_mut_unchecked();
            let slice = &mut self.cache.as_mut_unchecked()
                [..(self.align.frames_to_bytes(numframeswritten as usize))];
            if likely_stable::unlikely(dwflags == 2) {
                slice.fill(0);
            }
            buffer
                .push_entire_slice(slice)
                .unwrap_or_else(|e| error_tagged!(self.tag, "push overflow! {e}"));
            debug_tagged!(
                self.tag,
                "ReleaseBuffer called, written: {numframeswritten}"
            );
            Ok(())
        }
    }
}
impl Drop for RedirectRingbufAudioRenderClient {
    fn drop(&mut self) {
        info_tagged!(self.tag, "Producer dropped");
    }
}

fn formatter(
    w: &mut dyn std::io::Write,
    _: &mut DeferredNow,
    record: &Record,
) -> std::io::Result<()> {
    write!(
        w,
        "{} [{}] {}",
        record.level(),
        record.target(),
        record.args()
    )
}

fn get_device() -> WinResult<IMMDevice> {
    unsafe {
        let mut factory = std::ptr::null_mut();
        DllGetClassObject(&MMDeviceEnumerator, &IClassFactory::IID, &mut factory)
            .and_then(|| Ok(IClassFactory::from_raw(factory)))?
            .CreateInstance::<_, IMMDeviceEnumerator>(None)?
            .EnumAudioEndpoints(EDataFlow(2), DEVICE_STATE(1))?
            .Item(0)
    }
}

extern "system" fn setup(_: *mut c_void) -> u32 {
    std::panic::set_hook(Box::new(|panic_info| {
        error!("{panic_info}");
    }));
    let logger = Logger::with(LevelFilter::from(CONFIG.log_level))
        .format(formatter)
        .write_mode(WriteMode::Async);
    let handle = if !CONFIG.only_log_stdout {
        logger
            .log_to_file(
                FileSpec::default()
                    .basename("wasapi_relink")
                    .suppress_timestamp()
                    .directory(
                        CONFIG
                            .log_path
                            .as_ref()
                            .filter(|path| path.is_dir())
                            .map_or(Path::new("."), |p| p.as_ref()),
                    ),
            )
            .duplicate_to_stdout(Duplicate::All)
    } else {
        logger.log_to_stdout()
    }
    .start()
    .expect("unable to setup logger");
    _ = LOGGER_HANDLE.set(handle);
    info!(
        "Attempting to load config from working directory: {}",
        std::env::current_dir().map_or_else(
            |e| format!("unknown, err: {e}"),
            |path| path.display().to_string()
        )
    );
    match CONFIG.source {
        ConfigSource::Success => info!("Config loaded!"),
        ConfigSource::NoParse(ref e) => {
            warn!("Unable to parse config: {e}, using default values")
        }
        ConfigSource::NoFile => {
            info!("Config file not found, using default values")
        }
    }
    unsafe {
        let guard = DropGuard::new(CoInitializeEx(None, COINIT(0)), |hr| {
            if hr.is_ok() {
                CoUninitialize()
            }
        });
        let mut session = neohook::DetourTransaction::begin();
        if let Ok(device) = get_device() {
            ACTIVATE = session
                .attach_hotpatch(device.vtable().Activate as _, hooked_activate as _)
                .map(|p| std::mem::transmute(p))
                .ok();
            core::mem::forget(session.commit().expect("transaction failed"));
        } else {
            error!("Failed to get default device, skipping hook");
            session.abort();
        }
        guard.is_err().into()
    }
}

unsafe extern "system" fn spawn(r#fn: *mut ()) -> i32 {
    let mut handle = Owned::<HANDLE>::default();
    unsafe {
        _ = NtCreateThreadEx(
            &mut *handle,
            THREAD_ALL_ACCESS,
            core::ptr::null_mut(),
            GetCurrentProcess(),
            r#fn,
            if r#fn == spawn as _ {
                setup as _
            } else {
                core::ptr::null_mut()
            },
            if r#fn == spawn as _ { 0x2 } else { 0 }, // 2 = THREAD_CREATE_FLAGS_SKIP_THREAD_ATTACH
            0,
            0,
            0,
            core::ptr::null_mut(),
        );
    }
    0
}

#[unsafe(export_name = "proxy")]
extern "C" fn proxy_dummy() {}

#[unsafe(no_mangle)]
unsafe extern "system" fn DllMain(_: HINSTANCE, reason: u32, _: *mut c_void) -> BOOL {
    match reason {
        1 => unsafe {
            spawn(spawn as _);
            let mut discard = HMODULE::default();
            GetModuleHandleExW(1 | 4, PCWSTR::from_raw(proxy_dummy as _), &mut discard).ok();
            DisableThreadLibraryCalls(discard).is_ok().into()
        },
        _ => TRUE,
    }
}
