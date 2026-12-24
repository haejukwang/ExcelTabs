# ExcelTabs.ps1
# 버전: v13 (2026-12-24)
# 열린 엑셀 파일들을 화면 위에 탭으로 보여주는 작은 탭바
# - 탭 클릭: 해당 파일로 전환 (최소화돼 있으면 복원)
# - "::" 부분을 끌면 이동, 가장자리를 끌면 크기 조절
# - 화면 배치(떠 있기 가로/세로, 자리 차지 왼쪽/위/오른쪽/아래)는 탭바 오른쪽 클릭으로 바로 변경
# - 탭이 넘치면 화살표(또는 마우스 휠)로 넘기기, 또는 여러 줄 표시 (환경설정)
# - 탭 오른쪽 클릭: 이동 / 고정 / 폴더 열기 / 경로 복사 / 파일 닫기
# - 탭 오른쪽 주황 점: 저장 안 한 파일, 왼쪽 노란 줄: 고정 탭
# - 탭에 마우스를 올리면 오른쪽에 X: 누르면 그 파일 닫기
# - 자리 차지: 화면 가장자리에 붙고, 최대화한 창이 탭바를 피함
# - 종료: 트레이 아이콘 또는 탭바 빈 곳 오른쪽 클릭 > 종료 (탭바에 x 버튼 없음)
# - 엑셀 창이 하나도 없으면 탭바 자동 숨김, 엑셀을 열면 다시 표시 (환경설정에서 변경)
# - 트레이 아이콘 오른쪽 클릭: 환경설정 / 숨기기,보이기 / 종료
# - 단축키(기본): Ctrl+Alt+PageUp,위 이전 / Ctrl+Alt+PageDown,아래 다음
#                 Ctrl+Alt+1~9 n번째, Ctrl+Alt+0 마지막
#                 Ctrl+Alt+Z 직전 파일, Ctrl+Alt+F 빠른 검색 (환경설정에서 변경)
# - 설정 파일: %APPDATA%\ExcelTabs\settings.json

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# 이미 실행 중이면 하나만 유지
$createdNew = $false
$mutex = New-Object System.Threading.Mutex($true, 'Local\ExcelTabs_SingleInstance', [ref]$createdNew)
if (-not $createdNew) {
    [void][System.Windows.Forms.MessageBox]::Show('엑셀탭이 이미 실행 중입니다.' + "`n" + '작업 표시줄 오른쪽 트레이 아이콘을 확인하세요.', '엑셀탭')
    exit
}

if (-not ("TabBar" -as [type])) {
try {
Add-Type -ReferencedAssemblies System.Windows.Forms, System.Drawing -IgnoreWarnings -ErrorAction Stop -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

public class IntEventArgs : EventArgs {
    public int Value;
    public IntEventArgs(int v) { Value = v; }
}

public static class XlWin {
    private delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")] private static extern bool EnumWindows(EnumProc cb, IntPtr lParam);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int cmd);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] private static extern int GetWindowThreadProcessId(IntPtr hWnd, out int pid);

    // 창이 속한 프로세스 번호
    public static int ProcessOf(IntPtr h) {
        int pid;
        GetWindowThreadProcessId(h, out pid);
        return pid;
    }

    // "핸들|제목" 형식으로 보이는 엑셀 창 목록을 돌려줌
    public static string[] ListExcel() {
        var result = new List<string>();
        EnumProc cb = delegate (IntPtr h, IntPtr l) {
            if (!IsWindowVisible(h)) return true;
            var cls = new StringBuilder(64);
            GetClassName(h, cls, cls.Capacity);
            if (cls.ToString() != "XLMAIN") return true;
            var title = new StringBuilder(512);
            GetWindowText(h, title, title.Capacity);
            string t = title.ToString();
            if (t.Length == 0) return true;
            result.Add(h.ToInt64().ToString() + "|" + t);
            return true;
        };
        EnumWindows(cb, IntPtr.Zero);
        GC.KeepAlive(cb);
        return result.ToArray();
    }
}

// 엑셀에서 파일 순서/전체 경로/저장 여부를 백그라운드 스레드로 읽어 옴
// (엑셀이 바빠도 탭바가 멈추지 않게, COM 객체는 매번 바로 해제)
public static class XlCom {
    private static readonly object gate = new object();
    private static readonly AutoResetEvent kick = new AutoResetEvent(false);
    private static string[] snap;
    private static int seq;
    private static Thread th;
    public static int Interval = 2000;

    public static void Start() {
        if (th != null) return;
        th = new Thread(Loop);
        th.IsBackground = true;
        th.SetApartmentState(ApartmentState.MTA);
        th.Start();
    }
    public static void Kick() { kick.Set(); }
    public static int Seq { get { lock (gate) return seq; } }
    // "핸들|저장됨(1/0)|전체경로" 목록, 엑셀 순서대로. 아직 없으면 null
    public static string[] Snapshot { get { lock (gate) return snap; } }

    private static void Loop() {
        while (true) {
            kick.WaitOne(Interval);
            string[] r = Query();
            if (r != null) lock (gate) { snap = r; seq++; }
        }
    }
    private static object Get(object o, string name) {
        return o.GetType().InvokeMember(name, BindingFlags.GetProperty, null, o, null);
    }
    private static object Item(object coll, int i) {
        return coll.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, coll, new object[] { i });
    }
    private static void Rel(object o) {
        if (o != null && Marshal.IsComObject(o)) { try { Marshal.ReleaseComObject(o); } catch { } }
    }
    private static string[] Query() {
        object xl = null, wbs = null;
        List<string> list = new List<string>();
        try {
            xl = Marshal.GetActiveObject("Excel.Application");
            wbs = Get(xl, "Workbooks");
            int n = Convert.ToInt32(Get(wbs, "Count"));
            for (int i = 1; i <= n; i++) {
                object wb = null, wins = null;
                try {
                    wb = Item(wbs, i);
                    string full = Convert.ToString(Get(wb, "FullName"));
                    bool saved = Convert.ToBoolean(Get(wb, "Saved"));
                    wins = Get(wb, "Windows");
                    int m = Convert.ToInt32(Get(wins, "Count"));
                    for (int j = 1; j <= m; j++) {
                        object w = null;
                        try {
                            w = Item(wins, j);
                            long h = Convert.ToInt64(Get(w, "Hwnd"));
                            list.Add(h.ToString() + "|" + (saved ? "1" : "0") + "|" + full);
                        } catch { } finally { Rel(w); }
                    }
                } finally { Rel(wins); Rel(wb); }
            }
            return list.ToArray();
        } catch {
            return null;
        } finally {
            Rel(wbs); Rel(xl);
        }
    }
}

#pragma warning disable 414, 649
// 탭바 창. 버튼을 여러 개 만들지 않고 창 하나에 탭을 직접 그림 (가볍게)
public class TabBar : Form {
    [DllImport("user32.dll")] private static extern bool RegisterHotKey(IntPtr hWnd, int id, int mods, int vk);
    [DllImport("user32.dll")] private static extern bool UnregisterHotKey(IntPtr hWnd, int id);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int RegisterWindowMessage(string name);
    [DllImport("shell32.dll")] private static extern IntPtr SHAppBarMessage(int msg, ref APPBARDATA data);

    [StructLayout(LayoutKind.Sequential)]
    private struct RECT { public int Left, Top, Right, Bottom; }

    [StructLayout(LayoutKind.Sequential)]
    private struct WINDOWPOS {
        public IntPtr hwnd, hwndInsertAfter;
        public int x, y, cx, cy, flags;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct APPBARDATA {
        public int cbSize;
        public IntPtr hWnd;
        public int uCallbackMessage;
        public int uEdge;
        public RECT rc;
        public IntPtr lParam;
    }

    public event EventHandler<IntEventArgs> TabClicked;
    public event EventHandler<IntEventArgs> TabRightClicked;
    public event EventHandler<IntEventArgs> TabCloseClicked;
    public string TabCloseTip = "Close file";
    public event EventHandler<IntEventArgs> HotkeyPressed;
    public event EventHandler CloseClicked;
    public event EventHandler BoundsCommitted;

    public bool Vertical;
    public bool MultiRow;
    public bool ShowNumbers = true;
    public int UserW;          // 0 = 자동
    public int UserH;          // 0 = 자동 (세로 모드만)
    public string EmptyText = "No Excel";
    public string CloseTip = "Close";
    public ContextMenuStrip MainMenu;

    // 자리 차지 모드 (AppBar): 화면 가장자리를 탭바 자리로 등록
    public bool Docked;
    public int DockEdge;                 // 0 왼쪽, 1 위, 2 오른쪽, 3 아래
    private Rectangle monRect;           // 붙을 모니터
    private bool abReg;
    private int abMsg;
    private Rectangle abWant, abSet;

    private const int P = 4, GAP = 2, GRIP = 16, CLOSE = 0, ARROW = 16;   // CLOSE = 0: x 버튼 없음 (종료는 메뉴에서)
    private const int HIT_NONE = -1, HIT_CLOSE = -2, HIT_PREV = -3, HIT_NEXT = -4;

    private readonly Font fText = new Font("Malgun Gothic", 9f);
    private readonly Font fNum = new Font("Malgun Gothic", 7f);
    private readonly Color cBar = Color.FromArgb(40, 40, 40);
    private readonly Color cTab = Color.FromArgb(70, 70, 70);
    private readonly Color cHover = Color.FromArgb(95, 95, 95);
    private readonly Color cActive = Color.FromArgb(33, 115, 70);
    private readonly Color cActiveHover = Color.FromArgb(45, 140, 88);
    private readonly Color cDim = Color.Gray;
    private readonly Color cNum = Color.FromArgb(175, 175, 175);
    private readonly Color cNumActive = Color.FromArgb(205, 235, 215);
    private readonly Color cOff = Color.FromArgb(85, 85, 85);
    private readonly Color cPin = Color.FromArgb(255, 190, 40);
    private readonly Color cDirty = Color.FromArgb(255, 150, 60);
    private const TextFormatFlags TF = TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding;

    private int rowH;                      // 지금 방향의 탭 높이
    private readonly int rowHV, rowHH;     // 세로용, 가로용 (가로는 얇게)
    private const int PVH = 2;             // 가로일 때 위아래 여백
    private string[] names = new string[0];
    private string[] tips = new string[0];
    private int[] flags = new int[0];      // 1 = 저장 안 됨, 2 = 고정
    private int active = -1;
    private int[] tabW = new int[0];
    private int[] numW = new int[0];
    private Rectangle[] tabR = new Rectangle[0];
    private Rectangle gripR, closeR, prevR, nextR, viewR;
    private bool overflow;
    private int first, maxFirst;
    private int hover = HIT_NONE;
    private bool hoverX;                   // 마우스가 탭의 X 위에 있음
    private const int XS = 14;             // 탭 X 크기
    private bool inLayout, inSizeMove;
    private readonly ToolTip tip = new ToolTip();
    private readonly List<int> hotIds = new List<int>();

    public TabBar() {
        Text = "ExcelTabs";
        FormBorderStyle = FormBorderStyle.None;
        ShowInTaskbar = false;
        TopMost = true;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.Manual;
        AutoScaleMode = AutoScaleMode.None;
        BackColor = cBar;
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                 ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
        rowHV = Math.Max(22, fText.Height + 8);
        rowHH = Math.Max(16, fText.Height + 2);   // 엑셀 상태 표시줄 정도 높이
        rowH = rowHV;
        tip.ShowAlways = true;
    }

    // true면 처음 실행할 때 화면에 띄우지 않고 시작 (엑셀이 없을 때 등)
    public bool StartHidden;

    protected override void SetVisibleCore(bool value) {
        if (StartHidden && value) {
            StartHidden = false;
            if (!IsHandleCreated) CreateHandle();
            base.SetVisibleCore(false);
            return;
        }
        base.SetVisibleCore(value);
    }

    // 탭바를 보여줄 때 엑셀에서 포커스를 뺏지 않음
    protected override bool ShowWithoutActivation { get { return true; } }

    public int TabCount { get { return names.Length; } }

    public void SetTabs(string[] n, string[] t, int[] f, int act) {
        names = n ?? new string[0];
        tips = t ?? new string[0];
        flags = f ?? new int[0];
        bool changed = act != active;
        active = act;
        hover = HIT_NONE;
        hoverX = false;
        Measure();
        DoLayout();
        if (changed) EnsureVisible(active);
        Invalidate();
    }

    public void Relayout() {
        Measure();
        DoLayout();
        EnsureVisible(active);
        Invalidate();
    }

    private void Measure() {
        int n = names.Length;
        tabW = new int[n];
        numW = new int[n];
        for (int i = 0; i < n; i++) {
            int tw = TextRenderer.MeasureText(names[i], fText, Size.Empty, TF).Width;
            int nw = ShowNumbers ? TextRenderer.MeasureText((i + 1).ToString(), fNum, Size.Empty, TF).Width + 5 : 0;
            numW[i] = nw;
            tabW[i] = 8 + nw + tw + 6 + XS + 4;   // 오른쪽에 X(또는 저장 안 됨 점) 자리
        }
    }

    private int Pos(int i) { return Vertical ? tabR[i].Y : tabR[i].X; }
    private int Offset() { return (overflow && names.Length > 0) ? Pos(first) : 0; }

    // 주어진 크기 기준으로 각 영역 위치를 계산하고 창 크기를 돌려줌
    private Size ComputeLayout(int uw, int uh) {
        Rectangle wa = Screen.FromRectangle(Bounds).WorkingArea;
        int n = names.Length;
        rowH = Vertical ? rowHV : rowHH;
        tabR = new Rectangle[n];
        prevR = nextR = Rectangle.Empty;
        overflow = false;
        int W, H;
        if (!Vertical) {
            int fixedW = P + GRIP + GAP + CLOSE + P;
            int sum = 0;
            for (int i = 0; i < n; i++) sum += tabW[i] + GAP;
            if (n == 0) sum = TextRenderer.MeasureText(EmptyText, fText, Size.Empty, TF).Width + 10;
            int minW = fixedW + 2 * (ARROW + GAP) + 60;
            W = uw > 0 ? uw : Math.Min(fixedW + sum, wa.Width);
            W = Math.Max(W, minW);
            int avail = W - fixedW;
            int x0 = P + GRIP + GAP;
            if (MultiRow) {
                int x = 0, y = 0;
                for (int i = 0; i < n; i++) {
                    int w = Math.Min(tabW[i], avail);
                    if (x > 0 && x + w > avail) { x = 0; y += rowH + GAP; }
                    tabR[i] = new Rectangle(x, y, w, rowH);
                    x += w + GAP;
                }
                int rows = y / (rowH + GAP) + 1;
                H = 2 * PVH + rows * rowH + (rows - 1) * GAP;
                viewR = new Rectangle(x0, PVH, avail, H - 2 * PVH);
            } else {
                int x = 0;
                for (int i = 0; i < n; i++) {
                    tabR[i] = new Rectangle(x, 0, tabW[i], rowH);
                    x += tabW[i] + GAP;
                }
                overflow = n > 0 && sum - GAP > avail;
                H = 2 * PVH + rowH;
                if (overflow) {
                    prevR = new Rectangle(x0, PVH, ARROW, rowH);
                    viewR = new Rectangle(prevR.Right + GAP, PVH, avail - 2 * (ARROW + GAP), rowH);
                    nextR = new Rectangle(viewR.Right + GAP, PVH, ARROW, rowH);
                } else {
                    viewR = new Rectangle(x0, PVH, avail, rowH);
                }
            }
            gripR = new Rectangle(P, PVH, GRIP, H - 2 * PVH);
            closeR = new Rectangle(W - P - CLOSE, PVH, CLOSE, rowH);
        } else {
            int maxTab = 0;
            for (int i = 0; i < n; i++) maxTab = Math.Max(maxTab, tabW[i]);
            W = uw > 0 ? uw : Math.Max(140, Math.Min(maxTab + 2 * P, Math.Min(320, wa.Width)));
            W = Math.Max(W, 100);
            int top = P + rowH + GAP;
            int sum = n > 0 ? n * (rowH + GAP) - GAP : rowH;
            H = uh > 0 ? uh : Math.Min(top + sum + P, wa.Height);
            H = Math.Max(H, top + 2 * (ARROW + GAP) + rowH + P);
            int avail = H - top - P;
            for (int i = 0; i < n; i++) tabR[i] = new Rectangle(0, i * (rowH + GAP), W - 2 * P, rowH);
            overflow = n > 0 && sum > avail;
            if (overflow) {
                prevR = new Rectangle(P, top, W - 2 * P, ARROW);
                viewR = new Rectangle(P, prevR.Bottom + GAP, W - 2 * P, avail - 2 * (ARROW + GAP));
                nextR = new Rectangle(P, viewR.Bottom + GAP, W - 2 * P, ARROW);
            } else {
                viewR = new Rectangle(P, top, W - 2 * P, avail);
            }
            gripR = new Rectangle(P, P, W - 2 * P - CLOSE - GAP, rowH);
            closeR = new Rectangle(W - P - CLOSE, P, CLOSE, rowH);
        }
        maxFirst = 0;
        if (overflow) {
            int end = Vertical ? tabR[n - 1].Bottom : tabR[n - 1].Right;
            int view = Vertical ? viewR.Height : viewR.Width;
            int k = 0;
            while (k < n - 1 && end - Pos(k) > view) k++;
            maxFirst = k;
        }
        if (first > maxFirst) first = maxFirst;
        return new Size(W, H);
    }

    private void DoLayout() {
        if (Docked && abReg) {
            if (inSizeMove) ComputeLayout(Width, Height);
            else DockLayout();
            return;
        }
        Size s = ComputeLayout(UserW, UserH);
        if (s != Size) { inLayout = true; Size = s; inLayout = false; }
        if (!inSizeMove) KeepOnScreen();
    }

    // ---- 자리 차지 모드 ----
    public void SetDock(bool on, int edge, Point monitorPoint) {
        if (on) {
            monRect = Screen.FromPoint(monitorPoint).Bounds;
            DockEdge = edge;
            Vertical = edge == 0 || edge == 2;
            Docked = true;
            abWant = Rectangle.Empty;
            if (Visible) AbRegister();
        } else {
            AbRemove();
            Docked = false;
        }
        Relayout();
    }

    private APPBARDATA NewAbd() {
        APPBARDATA d = new APPBARDATA();
        d.cbSize = Marshal.SizeOf(typeof(APPBARDATA));
        d.hWnd = Handle;
        return d;
    }

    private void AbRegister() {
        if (abReg) return;
        if (abMsg == 0) abMsg = RegisterWindowMessage("ExcelTabsAppBarMessage");
        APPBARDATA d = NewAbd();
        d.uCallbackMessage = abMsg;
        SHAppBarMessage(0, ref d);          // ABM_NEW
        abReg = true;
        abWant = Rectangle.Empty;
    }

    public void AbRemove() {
        if (!abReg) return;
        APPBARDATA d = NewAbd();
        SHAppBarMessage(1, ref d);          // ABM_REMOVE
        abReg = false;
        abWant = Rectangle.Empty;
    }

    private static RECT EdgeRect(Rectangle r, int edge, int t) {
        RECT x = new RECT();
        x.Left = r.Left; x.Top = r.Top; x.Right = r.Right; x.Bottom = r.Bottom;
        if (edge == 0) x.Right = r.Left + t;
        else if (edge == 1) x.Bottom = r.Top + t;
        else if (edge == 2) x.Left = r.Right - t;
        else x.Top = r.Bottom - t;
        return x;
    }

    private static Rectangle ToRect(RECT r) { return Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom); }

    // 화면 배율(125%, 150% 등)이 있으면 이 프로그램이 보는 좌표와 실제 화면 픽셀이 다름.
    // 윈도우의 자리 예약(AppBar)은 실제 픽셀 기준이라, 예약할 때만 실제 픽셀로 바꿔서 보냄.
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct DEVMODE {
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string dmDeviceName;
        public short dmSpecVersion, dmDriverVersion, dmSize, dmDriverExtra;
        public int dmFields;
        public int dmPositionX, dmPositionY;
        public int dmDisplayOrientation, dmDisplayFixedOutput;
        public short dmColor, dmDuplex, dmYResolution, dmTTOption, dmCollate;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string dmFormName;
        public short dmLogPixels;
        public int dmBitsPerPel, dmPelsWidth, dmPelsHeight, dmDisplayFlags, dmDisplayFrequency;
        public int dmICMMethod, dmICMIntent, dmMediaType, dmDitherType, dmReserved1, dmReserved2, dmPanningWidth, dmPanningHeight;
    }
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern bool EnumDisplaySettings(string deviceName, int modeNum, ref DEVMODE dm);

    // monRect(프로그램 좌표) -> 실제 픽셀 배율과 모니터의 실제 픽셀 시작점
    private void MonitorScale(out double sc, out int ox, out int oy) {
        sc = 1; ox = monRect.X; oy = monRect.Y;
        try {
            Screen scr = Screen.FromRectangle(monRect);
            DEVMODE dm = new DEVMODE();
            dm.dmSize = (short)Marshal.SizeOf(typeof(DEVMODE));
            if (EnumDisplaySettings(scr.DeviceName, -1, ref dm) && dm.dmPelsWidth > 0 && monRect.Width > 0) {
                double k = dm.dmPelsWidth / (double)monRect.Width;
                if (Math.Abs(k - 1.0) > 0.01) { sc = k; ox = dm.dmPositionX; oy = dm.dmPositionY; }
            }
        } catch { }
    }

    private static int Px(int v, double sc) { return (int)Math.Round(v * sc); }

    private Rectangle ToLogical(Rectangle p, double sc, int ox, int oy) {
        int l = monRect.X + (int)Math.Round((p.Left - ox) / sc);
        int t = monRect.Y + (int)Math.Round((p.Top - oy) / sc);
        int r = monRect.X + (int)Math.Round((p.Right - ox) / sc);
        int b = monRect.Y + (int)Math.Round((p.Bottom - oy) / sc);
        return Rectangle.FromLTRB(l, t, r, b);
    }

    private void DockLayout() {
        bool vert = DockEdge == 0 || DockEdge == 2;
        Rectangle r = monRect;
        double sc; int ox, oy;
        MonitorScale(out sc, out ox, out oy);
        Rectangle pm = new Rectangle(ox, oy, Px(r.Width, sc), Px(r.Height, sc));   // 실제 픽셀 모니터
        int thick = vert ? ComputeLayout(UserW, r.Height).Width : ComputeLayout(r.Width, 0).Height;
        APPBARDATA d = NewAbd();
        d.uEdge = DockEdge;
        d.rc = EdgeRect(pm, DockEdge, Px(thick, sc));
        SHAppBarMessage(2, ref d);          // ABM_QUERYPOS: 작업 표시줄 등을 피한 자리
        Rectangle q = ToRect(d.rc);
        if (!vert) thick = ComputeLayout((int)Math.Round(q.Width / sc), 0).Height;
        d.rc = EdgeRect(q, DockEdge, Px(thick, sc));
        Rectangle want = ToRect(d.rc);
        if (want != abWant) {
            SHAppBarMessage(3, ref d);      // ABM_SETPOS
            abWant = want;
            abSet = ToLogical(ToRect(d.rc), sc, ox, oy);
        }
        Rectangle fin = abSet;
        ComputeLayout(fin.Width, fin.Height);
        if (Bounds != fin) { inLayout = true; Bounds = fin; inLayout = false; }
        Invalidate();
    }

    protected override void OnVisibleChanged(EventArgs e) {
        base.OnVisibleChanged(e);
        if (!Docked) return;
        if (Visible) { AbRegister(); DoLayout(); }
        else AbRemove();
    }

    private void KeepOnScreen() {
        Rectangle wa = Screen.FromRectangle(Bounds).WorkingArea;
        int x = Left, y = Top;
        if (x + Width > wa.Right) x = wa.Right - Width;
        if (x < wa.Left) x = wa.Left;
        if (y + Height > wa.Bottom) y = wa.Bottom - Height;
        if (y < wa.Top) y = wa.Top;
        if (x != Left || y != Top) Location = new Point(x, y);
    }

    public void EnsureVisible(int i) {
        if (!overflow || i < 0 || i >= names.Length) return;
        int view = Vertical ? viewR.Height : viewR.Width;
        if (i < first) { first = i; return; }
        int end = Vertical ? tabR[i].Bottom : tabR[i].Right;
        while (first < maxFirst && end - Pos(first) > view) first++;
    }

    public void ScrollBy(int d) {
        if (!overflow) return;
        int f = Math.Max(0, Math.Min(maxFirst, first + d));
        if (f == first) return;
        first = f;
        Point cp = PointToClient(Cursor.Position);
        hover = HitClient(cp);
        hoverX = OnX(hover, cp);
        Invalidate();
    }

    private Rectangle TabRect(int i, int off) {
        Rectangle r = tabR[i];
        if (Vertical) r.Offset(viewR.X, viewR.Y - off);
        else r.Offset(viewR.X - off, viewR.Y);
        return r;
    }

    // 탭 오른쪽의 X 자리
    private Rectangle XRect(Rectangle r) {
        return new Rectangle(r.Right - 4 - XS, r.Y + (r.Height - XS) / 2, XS, XS);
    }

    private bool OnX(int h, Point p) {
        return h >= 0 && h < names.Length && XRect(TabRect(h, Offset())).Contains(p);
    }

    private int HitClient(Point p) {
        if (overflow && prevR.Contains(p)) return HIT_PREV;
        if (overflow && nextR.Contains(p)) return HIT_NEXT;
        if (!viewR.Contains(p)) return HIT_NONE;
        int off = Offset();
        for (int i = 0; i < names.Length; i++)
            if (TabRect(i, off).Contains(p)) return i;
        return HIT_NONE;
    }

    protected override void OnPaint(PaintEventArgs e) {
        Graphics g = e.Graphics;
        g.Clear(cBar);
        TextRenderer.DrawText(g, "::", fText, gripR, cDim, TF | TextFormatFlags.HorizontalCenter);
        if (overflow) {
            DrawArrow(g, prevR, true, first > 0, hover == HIT_PREV);
            DrawArrow(g, nextR, false, first < maxFirst, hover == HIT_NEXT);
        }
        if (names.Length == 0) {
            Rectangle er = new Rectangle(viewR.X + 4, viewR.Y, viewR.Width - 4, rowH);
            TextRenderer.DrawText(g, EmptyText, fText, er, cDim, TF | TextFormatFlags.EndEllipsis);
            return;
        }
        g.SetClip(viewR);
        int off = Offset();
        TextFormatFlags clip = TextFormatFlags.PreserveGraphicsClipping;
        for (int i = 0; i < names.Length; i++) {
            Rectangle r = TabRect(i, off);
            if (!r.IntersectsWith(viewR)) continue;
            Color back = i == active ? (hover == i ? cActiveHover : cActive) : (hover == i ? cHover : cTab);
            using (SolidBrush b = new SolidBrush(back)) g.FillRectangle(b, r);
            int fl = i < flags.Length ? flags[i] : 0;
            if ((fl & 2) != 0) using (SolidBrush pb = new SolidBrush(cPin)) g.FillRectangle(pb, r.X, r.Y, 3, r.Height);
            Rectangle xr = XRect(r);
            if (hover == i) {
                // 마우스를 올린 탭에만 X
                if (hoverX) using (SolidBrush xb = new SolidBrush(Color.FromArgb(200, 60, 60))) g.FillRectangle(xb, xr);
                using (Pen xp = new Pen(hoverX ? Color.White : Color.FromArgb(220, 220, 220), 1.5f)) {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.DrawLine(xp, xr.X + 4, xr.Y + 4, xr.Right - 4, xr.Bottom - 4);
                    g.DrawLine(xp, xr.Right - 4, xr.Y + 4, xr.X + 4, xr.Bottom - 4);
                    g.SmoothingMode = SmoothingMode.Default;
                }
            } else if ((fl & 1) != 0) {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                using (SolidBrush db = new SolidBrush(cDirty)) g.FillEllipse(db, xr.X + XS / 2 - 3, xr.Y + XS / 2 - 3, 7, 7);
                g.SmoothingMode = SmoothingMode.Default;
            }
            int x = r.X + 8;
            if (ShowNumbers) {
                Rectangle nr = new Rectangle(x, r.Y + 1, numW[i], r.Height);
                TextRenderer.DrawText(g, (i + 1).ToString(), fNum, nr, i == active ? cNumActive : cNum, TF | clip);
                x += numW[i];
            }
            Rectangle tr = new Rectangle(x, r.Y, Math.Max(0, xr.X - 4 - x), r.Height);
            TextRenderer.DrawText(g, names[i], fText, tr, Color.White, TF | clip | TextFormatFlags.EndEllipsis);
        }
        g.ResetClip();
    }

    private void DrawArrow(Graphics g, Rectangle r, bool back, bool enabled, bool hot) {
        if (hot && enabled) using (SolidBrush hb = new SolidBrush(cHover)) g.FillRectangle(hb, r);
        int cx = r.X + r.Width / 2, cy = r.Y + r.Height / 2, s = 4;
        Point[] pts;
        if (!Vertical)
            pts = back ? new Point[] { new Point(cx + 2, cy - s), new Point(cx + 2, cy + s), new Point(cx - 2, cy) }
                       : new Point[] { new Point(cx - 2, cy - s), new Point(cx - 2, cy + s), new Point(cx + 2, cy) };
        else
            pts = back ? new Point[] { new Point(cx - s, cy + 2), new Point(cx + s, cy + 2), new Point(cx, cy - 2) }
                       : new Point[] { new Point(cx - s, cy - 2), new Point(cx + s, cy - 2), new Point(cx, cy + 2) };
        g.SmoothingMode = SmoothingMode.AntiAlias;
        using (SolidBrush b = new SolidBrush(enabled ? Color.White : cOff)) g.FillPolygon(b, pts);
        g.SmoothingMode = SmoothingMode.Default;
    }

    protected override void OnMouseMove(MouseEventArgs e) {
        base.OnMouseMove(e);
        int h = HitClient(e.Location);
        bool x = OnX(h, e.Location);
        if (h == hover && x == hoverX) return;
        hover = h;
        hoverX = x;
        Invalidate();
        string t = null;
        if (x) t = TabCloseTip;
        else if (h >= 0 && h < tips.Length) t = tips[h];
        else if (h == HIT_CLOSE) t = CloseTip;
        tip.SetToolTip(this, t);
    }

    protected override void OnMouseLeave(EventArgs e) {
        base.OnMouseLeave(e);
        if (hover != HIT_NONE) { hover = HIT_NONE; hoverX = false; Invalidate(); }
    }

    protected override void OnMouseUp(MouseEventArgs e) {
        base.OnMouseUp(e);
        int h = HitClient(e.Location);
        if (e.Button == MouseButtons.Right) {
            if (h >= 0) { if (TabRightClicked != null) TabRightClicked(this, new IntEventArgs(h)); }
            else if (MainMenu != null) MainMenu.Show(Cursor.Position);
            return;
        }
        if (e.Button != MouseButtons.Left) return;
        if (h == HIT_CLOSE) { if (CloseClicked != null) CloseClicked(this, EventArgs.Empty); }
        else if (h == HIT_PREV) ScrollBy(-1);
        else if (h == HIT_NEXT) ScrollBy(1);
        else if (h >= 0 && OnX(h, e.Location)) { if (TabCloseClicked != null) TabCloseClicked(this, new IntEventArgs(h)); }
        else if (h >= 0) { if (TabClicked != null) TabClicked(this, new IntEventArgs(h)); }
    }

    protected override void OnMouseWheel(MouseEventArgs e) {
        base.OnMouseWheel(e);
        ScrollBy(e.Delta > 0 ? -1 : 1);
    }

    protected override void OnResize(EventArgs e) {
        base.OnResize(e);
        if (inLayout) return;
        if (inSizeMove) { UserW = Width; if (Vertical && !Docked) UserH = Height; }
        DoLayout();
        Invalidate();
    }

    // ---- 전역 단축키 ----
    public bool AddHotkey(int id, int mods, int vk) {
        bool ok = RegisterHotKey(Handle, id, mods, vk);
        if (ok) hotIds.Add(id);
        return ok;
    }

    public void ClearHotkeys() {
        foreach (int id in hotIds) UnregisterHotKey(Handle, id);
        hotIds.Clear();
    }

    protected override void OnFormClosed(FormClosedEventArgs e) {
        ClearHotkeys();
        AbRemove();
        tip.Dispose();
        base.OnFormClosed(e);
    }

    // 가장자리에서 크기 조절, "::" 부분은 끌어서 이동
    private int HitNc(IntPtr lp) {
        long v = lp.ToInt64();
        Point p = PointToClient(new Point((short)(v & 0xFFFF), (short)((v >> 16) & 0xFFFF)));
        bool l = p.X < P, r = p.X >= Width - P, t = p.Y < P, b = p.Y >= Height - P;
        if (Docked) {
            // 붙어 있을 때는 이동 불가, 세로면 안쪽 가장자리로 폭만 조절
            if (DockEdge == 0 && r) return 11;
            if (DockEdge == 2 && l) return 10;
            return 1;
        }
        if (Vertical) {
            if (t && l) return 13;
            if (t && r) return 14;
            if (b && l) return 16;
            if (b && r) return 17;
            if (t) return 12;
            if (b) return 15;
        }
        if (l) return 10;
        if (r) return 11;
        if (gripR.Contains(p)) return 2;
        return 1;
    }

    private void OnSizing(int edge, IntPtr lp) {
        RECT r = (RECT)Marshal.PtrToStructure(lp, typeof(RECT));
        bool leftSide = edge == 1 || edge == 4 || edge == 7;
        bool topSide = edge == 3 || edge == 4 || edge == 5;
        int w = r.Right - r.Left, h = r.Bottom - r.Top;
        Size s = ComputeLayout(w, Vertical ? h : 0);
        if (s.Width != w) { if (leftSide) r.Left = r.Right - s.Width; else r.Right = r.Left + s.Width; }
        if (s.Height != h) { if (topSide) r.Top = r.Bottom - s.Height; else r.Bottom = r.Top + s.Height; }
        Marshal.StructureToPtr(r, lp, false);
    }

    protected override void WndProc(ref Message m) {
        if (abMsg != 0 && m.Msg == abMsg) {
            long code = m.WParam.ToInt64();
            if (code == 1 && abReg && !inSizeMove) DockLayout();   // ABN_POSCHANGED
            else if (code == 2) TopMost = m.LParam == IntPtr.Zero;                              // ABN_FULLSCREENAPP
            return;
        }
        // 자리 차지 중에는 윈도우가 작업 영역을 바꾸면서 탭바까지 안쪽으로 밀어내는 경우가 있음.
        // 탭바 위치/크기는 항상 예약한 자리(abSet)로 고정 (사용자가 폭을 끄는 중일 때는 제외)
        if (m.Msg == 0x0046 && Docked && abReg && !inSizeMove && abSet.Width > 0 && abSet.Height > 0) {   // WM_WINDOWPOSCHANGING
            WINDOWPOS wp = (WINDOWPOS)Marshal.PtrToStructure(m.LParam, typeof(WINDOWPOS));
            bool fix = false;
            if ((wp.flags & 0x0002) == 0 && (wp.x != abSet.X || wp.y != abSet.Y)) { wp.x = abSet.X; wp.y = abSet.Y; fix = true; }              // SWP_NOMOVE 아님
            if ((wp.flags & 0x0001) == 0 && (wp.cx != abSet.Width || wp.cy != abSet.Height)) { wp.cx = abSet.Width; wp.cy = abSet.Height; fix = true; }   // SWP_NOSIZE 아님
            if (fix) Marshal.StructureToPtr(wp, m.LParam, false);
        }
        if (abReg) {
            if (m.Msg == 0x0006) { APPBARDATA d = NewAbd(); SHAppBarMessage(6, ref d); }        // WM_ACTIVATE -> ABM_ACTIVATE
            else if (m.Msg == 0x0047) { APPBARDATA d = NewAbd(); SHAppBarMessage(9, ref d); }   // WM_WINDOWPOSCHANGED
            else if (m.Msg == 0x007E) {                                                          // WM_DISPLAYCHANGE
                monRect = Screen.FromRectangle(Bounds).Bounds;
                abWant = Rectangle.Empty;
                DockLayout();
            }
        }
        switch (m.Msg) {
            case 0x0084: // WM_NCHITTEST
                base.WndProc(ref m);
                if (m.Result.ToInt64() == 1) m.Result = (IntPtr)HitNc(m.LParam);
                return;
            case 0x0020: // WM_SETCURSOR
                if ((m.LParam.ToInt64() & 0xFFFF) == 2) { Cursor.Current = Cursors.SizeAll; m.Result = (IntPtr)1; return; }
                break;
            case 0x00A3: // WM_NCLBUTTONDBLCLK: 최대화 방지
                m.Result = IntPtr.Zero;
                return;
            case 0x00A4: // WM_NCRBUTTONDOWN
                if (m.WParam.ToInt64() == 2) { m.Result = IntPtr.Zero; return; }
                break;
            case 0x00A5: // WM_NCRBUTTONUP: 손잡이 오른쪽 클릭 -> 메뉴
                if (m.WParam.ToInt64() == 2) {
                    if (MainMenu != null) MainMenu.Show(Cursor.Position);
                    m.Result = IntPtr.Zero;
                    return;
                }
                break;
            case 0x0024: // WM_GETMINMAXINFO: 작은 크기 허용
                base.WndProc(ref m);
                Marshal.WriteInt32(m.LParam, 24, 20);
                Marshal.WriteInt32(m.LParam, 28, 20);
                return;
            case 0x0214: // WM_SIZING
                OnSizing((int)m.WParam.ToInt64(), m.LParam);
                m.Result = (IntPtr)1;
                return;
            case 0x0231: // WM_ENTERSIZEMOVE
                inSizeMove = true;
                break;
            case 0x0232: // WM_EXITSIZEMOVE
                base.WndProc(ref m);
                inSizeMove = false;
                DoLayout();
                Invalidate();
                if (BoundsCommitted != null) BoundsCommitted(this, EventArgs.Empty);
                return;
            case 0x0312: // WM_HOTKEY
                if (HotkeyPressed != null) HotkeyPressed(this, new IntEventArgs((int)m.WParam.ToInt64()));
                m.Result = IntPtr.Zero;
                return;
        }
        base.WndProc(ref m);
    }
}
"@
} catch {
    # 실행 준비에 실패하면 조용히 끝나지 않고 이유를 보여줌
    [void][System.Windows.Forms.MessageBox]::Show('엑셀탭을 시작하지 못했습니다.' + "`n`n" + $_.Exception.Message, '엑셀탭 오류')
    exit
}
}

[System.Windows.Forms.Application]::EnableVisualStyles()

# ---- 상태 ----
$script:order      = New-Object System.Collections.Generic.List[long]   # 엑셀 기준 순서
$script:disp       = New-Object System.Collections.Generic.List[long]   # 화면 순서 (고정 탭이 앞)
$script:titles     = @{}
$script:info       = @{}        # 핸들 -> @(핸들, 저장됨, 전체경로)
$script:lastActive = [long]0
$script:prevActive = [long]0    # 직전 파일 (토글용)
$script:lastSig    = ''
$script:setSig     = ''
$script:kickSig    = $null
$script:kickSeq    = -1
$script:hotFail    = @()
$script:settingsOpen = $false
$script:dlgC       = @{}
$script:menuTab    = [long]0
$script:userHidden = $false     # 트레이에서 직접 숨김
$script:wantVisible = $true
$script:started    = $false
$maxChars          = 28

# ---- 단축키 목록 ----
$hotDefs = @(
    @{ Id = 1; Name = 'Prev';   Label = '이전 파일';        Def = 'Ctrl+Alt+PageUp' },
    @{ Id = 3; Name = 'Prev2';  Label = '이전 파일 (보조)'; Def = 'Ctrl+Alt+Up' },
    @{ Id = 2; Name = 'Next';   Label = '다음 파일';        Def = 'Ctrl+Alt+PageDown' },
    @{ Id = 4; Name = 'Next2';  Label = '다음 파일 (보조)'; Def = 'Ctrl+Alt+Down' },
    @{ Id = 5; Name = 'Toggle'; Label = '직전 파일로';      Def = 'Ctrl+Alt+Z' },
    @{ Id = 6; Name = 'Search'; Label = '빠른 검색';        Def = 'Ctrl+Alt+F' }
)

# ---- 설정 ----
$cfgDir  = Join-Path $env:APPDATA 'ExcelTabs'
$cfgPath = Join-Path $cfgDir 'settings.json'
$cfg = [ordered]@{
    Vertical    = $false   # 세로 모드
    MultiRow    = $false   # 넘칠 때 여러 줄 (가로 모드)
    ShowNumbers = $true    # 탭 번호 표시
    NumKeys     = $true    # Ctrl+Alt+숫자 단축키
    HideNoExcel = $true    # 엑셀 창이 하나도 없으면 탭바 숨기기
    FrontOnly   = $false   # 엑셀 창이 앞에 있을 때만 탭바 보이기
    HotPrev = ''; HotPrev2 = ''; HotNext = ''; HotNext2 = ''; HotToggle = ''; HotSearch = ''   # '' = 기본값, 'none' = 사용 안 함
    Pinned      = @()      # 고정 탭 (전체 경로)
    Docked      = $false   # 자리 차지 모드
    DockEdge    = 0        # 0 왼쪽, 1 위, 2 오른쪽, 3 아래
    DockW       = 0        # 자리 차지 모드 세로 폭 (0 = 자동)
    DockPX = $null; DockPY = $null              # 붙을 모니터 위치
    HX = $null; HY = $null; HW = 0             # 가로 모드 위치/너비 (0 = 자동)
    VX = $null; VY = $null; VW = 0; VH = 0     # 세로 모드 위치/크기
}
try {
    if (Test-Path $cfgPath) {
        $j = Get-Content -Path $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($p in $j.PSObject.Properties) {
            if ($cfg.Contains($p.Name)) { $cfg[$p.Name] = $p.Value }
        }
    }
} catch {}
$cfg.Pinned = @($cfg.Pinned | Where-Object { $_ })

function Save-Config {
    try {
        if (-not (Test-Path $cfgDir)) { [void](New-Item -ItemType Directory -Path $cfgDir -Force) }
        $cfg.Pinned = @($cfg.Pinned)
        ([pscustomobject]$cfg | ConvertTo-Json) | Set-Content -Path $cfgPath -Encoding UTF8
    } catch {}
}

# ---- 탭바 ----
$bar = New-Object TabBar
$bar.EmptyText = '열린 엑셀 없음'
$bar.CloseTip  = '탭바 닫기 (프로그램 종료, 엑셀은 그대로)'
$bar.TabCloseTip = '파일 닫기 (저장 안 했으면 엑셀이 물어봄)'

function Short-Name([string]$title) {
    # "파일.xlsx - Excel" -> "파일.xlsx"
    $n = $title -replace '\s+-\s+(Microsoft\s+)?Excel.*$', ''
    if ($n.Length -gt $maxChars) { $n = $n.Substring(0, $maxChars - 3) + '...' }
    return $n
}

function Set-Active([long]$h) {
    if ($h -ne $script:lastActive) {
        if ($script:lastActive -ne 0) { $script:prevActive = $script:lastActive }
        $script:lastActive = $h
    }
}

function Select-Excel([long]$v) {
    $h = [IntPtr]$v
    if ([XlWin]::IsIconic($h)) { [void][XlWin]::ShowWindow($h, 9) }   # SW_RESTORE
    [void][XlWin]::SetForegroundWindow($h)
    Set-Active $v
    Request-Refresh
}

# 이벤트 처리 중에 바로 다시 그리지 않도록, 잠깐 뒤에 다시 그림
function Request-Refresh {
    $script:lastSig = ''
    $refreshSoon.Stop()
    $refreshSoon.Start()
}

# 전체 경로 (모르면 빈 문자열)
function Get-Path([long]$h) {
    $p = $script:info[$h]
    if ($p) { return [string]$p[2] }
    return ''
}

# 고정 탭 구분용 키: 전체 경로, 없으면 창 제목
function Get-PinKey([long]$h) {
    $p = Get-Path $h
    if ($p) { return $p }
    return [string]$script:titles[$h]
}

function Update-Tabs {
    $fg = [XlWin]::GetForegroundWindow().ToInt64()

    $now = @{}
    foreach ($line in [XlWin]::ListExcel()) {
        $i = $line.IndexOf('|')
        $now[[long]$line.Substring(0, $i)] = $line.Substring($i + 1)
    }

    # 닫힌 창 제거, 새 창은 뒤에 추가 (탭 순서가 바뀌지 않게)
    for ($k = $script:order.Count - 1; $k -ge 0; $k--) {
        if (-not $now.ContainsKey($script:order[$k])) { $script:order.RemoveAt($k) }
    }
    foreach ($h in $now.Keys) {
        if (-not $script:order.Contains($h)) { $script:order.Add($h) }
    }

    # 엑셀 정보 (백그라운드에서 읽어 둔 것)
    $seq  = [XlCom]::Seq
    $snap = [XlCom]::Snapshot
    $info = @{}
    if ($null -ne $snap) {
        foreach ($line in $snap) {
            $p = $line.Split([char[]]@('|'), 3)
            $info[[long]$p[0]] = $p
        }
    }
    $script:info = $info

    # 열린 창 구성이 바뀌면 엑셀 순서를 새로 받아서 정렬
    $setSig = (@($now.Keys) | Sort-Object) -join ','
    if ($now.Count -eq 0) { $script:setSig = $setSig }
    if ($setSig -ne $script:setSig) {
        if ($script:kickSig -ne $setSig) {
            $script:kickSig = $setSig
            $script:kickSeq = $seq
            [XlCom]::Kick()
            Request-Refresh-Later
        } elseif ($seq -gt $script:kickSeq -and $null -ne $snap) {
            $script:setSig = $setSig
            $sorted = New-Object System.Collections.Generic.List[long]
            foreach ($line in $snap) {
                $h = [long]$line.Substring(0, $line.IndexOf('|'))
                if ($now.ContainsKey($h) -and -not $sorted.Contains($h)) { $sorted.Add($h) }
            }
            # 엑셀이 모르는 창(다른 엑셀 프로세스 등)은 뒤에 붙임
            foreach ($h in $script:order) {
                if (-not $sorted.Contains($h)) { $sorted.Add($h) }
            }
            $script:order = $sorted
        }
    }
    if ($now.ContainsKey($fg)) { Set-Active $fg }
    $script:titles = $now
    Update-Visibility $now $fg

    # 화면 순서: 고정 탭(고정한 순서) -> 나머지
    $disp = New-Object System.Collections.Generic.List[long]
    if ($cfg.Pinned.Count -gt 0) {
        $keyOf = @{}
        foreach ($h in $script:order) { $keyOf[$h] = Get-PinKey $h }
        foreach ($pk in $cfg.Pinned) {
            foreach ($h in $script:order) {
                if ($keyOf[$h] -eq $pk -and -not $disp.Contains($h)) { $disp.Add($h) }
            }
        }
    }
    $npin = $disp.Count
    foreach ($h in $script:order) { if (-not $disp.Contains($h)) { $disp.Add($h) } }
    $script:disp = $disp

    $n = $disp.Count
    $names = New-Object 'string[]' $n
    $tips  = New-Object 'string[]' $n
    $flags = New-Object 'int[]' $n
    $act = -1
    for ($i = 0; $i -lt $n; $i++) {
        $h = $disp[$i]
        $names[$i] = Short-Name $now[$h]
        $path = Get-Path $h
        $tip = if ($path) { $path } else { $now[$h] }
        $f = 0
        $p = $info[$h]
        if ($p -and $p[1] -eq '0') { $f = $f -bor 1; $tip += "`n(저장 안 됨)" }
        if ($i -lt $npin) { $f = $f -bor 2; $tip += "`n(고정)" }
        $tips[$i] = $tip
        $flags[$i] = $f
        if ($h -eq $script:lastActive) { $act = $i }
    }

    $sig = (($names -join ';') + '|' + ($tips -join ';') + '|' + ($flags -join ',') + '#' + $act)
    if ($sig -eq $script:lastSig) { return }
    $script:lastSig = $sig
    $bar.SetTabs($names, $tips, $flags, $act)
}

# 순서 정보가 곧 도착하므로 조금 뒤에 한 번 더 확인
function Request-Refresh-Later {
    $refreshLater.Stop()
    $refreshLater.Start()
}

# ---- 탭 이동 (단축키용) ----
function Move-Active([int]$d) {
    Update-Tabs
    $n = $script:disp.Count
    if ($n -eq 0) { return }
    $i = $script:disp.IndexOf($script:lastActive)
    if ($i -lt 0) { $i = if ($d -gt 0) { -1 } else { 0 } }
    $j = (($i + $d) % $n + $n) % $n
    Select-Excel $script:disp[$j]
}

function Go-Tab([int]$k) {   # 1~9: n번째, 0: 마지막
    Update-Tabs
    $n = $script:disp.Count
    if ($n -eq 0) { return }
    $j = if ($k -eq 0) { $n - 1 } else { $k - 1 }
    if ($j -ge $n) { return }
    Select-Excel $script:disp[$j]
}

function Go-Previous {
    Update-Tabs
    if ($script:prevActive -ne 0 -and $script:disp.Contains($script:prevActive)) {
        Select-Excel $script:prevActive
    }
}

# ---- 단축키 ----
function Get-Hot($def) {
    $v = [string]$cfg['Hot' + $def.Name]
    if ($v) { return $v }
    return $def.Def
}

# "Ctrl+Alt+Left" -> @(수식키, 가상키) / 잘못되면 $null
function Parse-Hotkey([string]$s) {
    $mods = 0; $key = $null
    foreach ($p in $s.Split('+')) {
        switch ($p.Trim()) {
            'Ctrl'  { $mods = $mods -bor 2 }
            'Alt'   { $mods = $mods -bor 1 }
            'Shift' { $mods = $mods -bor 4 }
            'Win'   { $mods = $mods -bor 8 }
            default { $key = $_ }
        }
    }
    if ($mods -eq 0 -or -not $key) { return $null }
    try { $vk = [int]([System.Windows.Forms.Keys]$key) } catch { return $null }
    return @($mods, $vk)
}

function Register-Hotkeys {
    $bar.ClearHotkeys()
    $fail = New-Object System.Collections.Generic.List[string]
    foreach ($d in $hotDefs) {
        $s = Get-Hot $d
        if ($s -eq 'none') { continue }
        $k = Parse-Hotkey $s
        if ($null -eq $k -or -not $bar.AddHotkey($d.Id, $k[0], $k[1])) { $fail.Add($s) }
    }
    if ($cfg.NumKeys) {
        $bad = @()
        for ($d = 0; $d -le 9; $d++) {
            if (-not $bar.AddHotkey(10 + $d, 3, 0x30 + $d)) { $bad += "$d" }   # Ctrl+Alt+숫자
        }
        if ($bad.Count -gt 0) { $fail.Add('Ctrl+Alt+' + ($bad -join ',')) }
    }
    $script:hotFail = @($fail)
    if ($fail.Count -gt 0) {
        $tray.ShowBalloonTip(10000, '엑셀탭: 단축키 등록 실패',
            ($fail -join ', ') + "`n다른 프로그램이 이미 쓰고 있을 수 있습니다. 트레이 아이콘 오른쪽 클릭 > 환경설정에서 바꿔 주세요.",
            [System.Windows.Forms.ToolTipIcon]::Warning)
    }
}

# ---- 위치/크기 ----
function Test-OnScreen($x, $y) {
    $pt = New-Object System.Drawing.Point(([int]$x + 20), ([int]$y + 10))
    foreach ($s in [System.Windows.Forms.Screen]::AllScreens) {
        if ($s.WorkingArea.Contains($pt)) { return $true }
    }
    return $false
}

function Save-Bounds {
    if ($cfg.Docked) {
        if ([int]$cfg.DockEdge -eq 0 -or [int]$cfg.DockEdge -eq 2) { $cfg.DockW = $bar.UserW }
        return
    }
    if ($cfg.Vertical) {
        $cfg.VX = $bar.Left; $cfg.VY = $bar.Top; $cfg.VW = $bar.UserW; $cfg.VH = $bar.UserH
    } else {
        $cfg.HX = $bar.Left; $cfg.HY = $bar.Top; $cfg.HW = $bar.UserW
    }
}

function Apply-Config([bool]$moveToSaved) {
    $bar.MultiRow    = [bool]$cfg.MultiRow
    $bar.ShowNumbers = [bool]$cfg.ShowNumbers
    if ($cfg.Docked) {
        $edge = [int]$cfg.DockEdge
        $bar.UserW = if ($edge -eq 0 -or $edge -eq 2) { [int]$cfg.DockW } else { 0 }
        $bar.UserH = 0
        if ($null -ne $cfg.DockPX -and $null -ne $cfg.DockPY -and (Test-OnScreen ([int]$cfg.DockPX - 20) ([int]$cfg.DockPY - 10))) {
            $pt = New-Object System.Drawing.Point([int]$cfg.DockPX, [int]$cfg.DockPY)
        } else {
            $pt = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds.Location
        }
        $bar.SetDock($true, $edge, $pt)
        return
    }
    if ($bar.Docked) { $bar.SetDock($false, 0, [System.Drawing.Point]::Empty); $moveToSaved = $true }
    $bar.Vertical    = [bool]$cfg.Vertical
    if ($cfg.Vertical) {
        $bar.UserW = [int]$cfg.VW; $bar.UserH = [int]$cfg.VH; $x = $cfg.VX; $y = $cfg.VY
    } else {
        $bar.UserW = [int]$cfg.HW; $bar.UserH = 0;            $x = $cfg.HX; $y = $cfg.HY
    }
    $bar.Relayout()
    if ($moveToSaved) {
        if ($null -ne $x -and $null -ne $y -and (Test-OnScreen $x $y)) {
            $bar.Location = New-Object System.Drawing.Point([int]$x, [int]$y)
        } else {
            $wa = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
            if ($cfg.Vertical) {
                $bar.Location = New-Object System.Drawing.Point(($wa.Right - $bar.Width), ($wa.Top + 100))
            } else {
                $bar.Location = New-Object System.Drawing.Point([int]($wa.Left + ($wa.Width - $bar.Width) / 2), $wa.Top)
            }
        }
        $bar.Relayout()
    }
}

# 보일지 결정: 트레이에서 직접 숨겼거나, 자동 숨김 조건이면 숨김
function Update-Visibility($now, [long]$fg) {
    $want = -not $script:userHidden
    if ($want -and $cfg.HideNoExcel -and $now.Count -eq 0) { $want = $false }
    if ($want -and $cfg.FrontOnly) {
        if ($fg -eq 0) {
            $want = $script:wantVisible      # 창 전환 중에는 그대로
        } else {
            $fgPid = [XlWin]::ProcessOf([IntPtr]$fg)
            $ok = ($fgPid -eq $PID)          # 탭바, 검색 창, 환경설정, 메뉴
            if (-not $ok) {
                foreach ($h in $now.Keys) {
                    if ([XlWin]::ProcessOf([IntPtr]$h) -eq $fgPid) { $ok = $true; break }   # 엑셀 (대화상자 포함)
                }
            }
            $want = $ok
        }
    }
    $script:wantVisible = $want
    if (-not $script:started) { return }
    if ($want -eq $bar.Visible) { return }
    if ($want) {
        [XlCom]::Interval = 2000
        [XlCom]::Kick()
        $bar.Show()
    } else {
        $bar.Hide()
        [XlCom]::Interval = 15000      # 숨겨져 있을 때는 엑셀 확인을 드물게
    }
}

function Toggle-Bar {
    $script:userHidden = -not $script:userHidden
    Update-Tabs
    if (-not $script:userHidden -and -not $bar.Visible) {
        $tray.ShowBalloonTip(5000, '엑셀탭', '지금은 자동으로 숨겨져 있습니다. (엑셀 창이 없거나 앞에 없음)' + "`n" + '엑셀을 열면 나타납니다. 환경설정에서 바꿀 수 있습니다.', [System.Windows.Forms.ToolTipIcon]::Info)
    }
}

function Set-TimerSpeed {
    # "엑셀이 앞에 있을 때만" 이면 더 빨리 반응하게
    $timer.Interval = if ($cfg.FrontOnly) { 350 } else { 700 }
}

# ---- 환경설정 창 ----
function Update-HotBoxText {
    foreach ($d in $hotDefs) {
        $tb = $script:dlgC['tb' + $d.Name]
        $t = [string]$tb.Tag
        if (-not $t)           { $tb.Text = $d.Def + '  (기본)' }
        elseif ($t -eq 'none') { $tb.Text = '(사용 안 함)' }
        else                   { $tb.Text = $t }
    }
    $c = $script:dlgC
    $sel = Get-PlacementChoice
    $c.gOver.Enabled = ($sel -eq 'FH' -or $sel -eq 'D1' -or $sel -eq 'D3')   # 가로일 때만
}

function Add-Ctl($parent, $ctl, [int]$x, [int]$y, [string]$text) {
    $ctl.Location = New-Object System.Drawing.Point($x, $y)
    if ($text) { $ctl.Text = $text }
    if ($ctl -is [System.Windows.Forms.CheckBox] -or $ctl -is [System.Windows.Forms.Label] -or $ctl -is [System.Windows.Forms.RadioButton]) { $ctl.AutoSize = $true }
    $parent.Controls.Add($ctl)
    return $ctl
}

function Show-Settings {
    if ($script:settingsOpen) { return }
    $script:settingsOpen = $true
    $bar.ClearHotkeys()   # 키 입력 상자에서 단축키를 받을 수 있게 잠시 해제
    try {
        $c = @{}
        $script:dlgC = $c
        $dlg = New-Object System.Windows.Forms.Form
        $dlg.Text = '엑셀탭 환경설정 (v13)'
        $dlg.Font = New-Object System.Drawing.Font('Malgun Gothic', 9)
        $dlg.FormBorderStyle = 'FixedDialog'
        $dlg.MaximizeBox = $false
        $dlg.MinimizeBox = $false
        $dlg.StartPosition = 'CenterScreen'
        $dlg.TopMost = $true
        $dlg.AutoScaleMode = 'None'
        $dlg.ClientSize = New-Object System.Drawing.Size(420, 688)

        $g0 = Add-Ctl $dlg (New-Object System.Windows.Forms.GroupBox) 10 8 '화면 배치'
        $g0.Size = New-Object System.Drawing.Size(400, 104)
        $cur = Get-CurrentPlacement
        $c.rbPl = @()
        $opts = @(
            @('FH', '떠 있기 (항상 위): 가로', 15, 22), @('FV', '떠 있기 (항상 위): 세로', 205, 22),
            @('D0', '자리 차지: 왼쪽', 15, 48),         @('D1', '자리 차지: 위', 205, 48),
            @('D2', '자리 차지: 오른쪽', 15, 74),       @('D3', '자리 차지: 아래', 205, 74)
        )
        foreach ($o in $opts) {
            $rb = Add-Ctl $g0 (New-Object System.Windows.Forms.RadioButton) $o[2] $o[3] $o[1]
            $rb.Tag = $o[0]
            $rb.Checked = ($o[0] -eq $cur)
            $c.rbPl += $rb
        }

        $c.gOver = Add-Ctl $dlg (New-Object System.Windows.Forms.GroupBox) 10 120 '탭이 넘칠 때 (가로일 때, 세로는 항상 화살표)'
        $c.gOver.Size = New-Object System.Drawing.Size(400, 52)
        $c.rbArrow = Add-Ctl $c.gOver (New-Object System.Windows.Forms.RadioButton) 15 20 '화살표로 넘기기'
        $c.rbMulti = Add-Ctl $c.gOver (New-Object System.Windows.Forms.RadioButton) 150 20 '여러 줄로 표시 (2줄, 3줄...)'
        $c.rbMulti.Checked = [bool]$cfg.MultiRow
        $c.rbArrow.Checked = -not [bool]$cfg.MultiRow

        $g3 = Add-Ctl $dlg (New-Object System.Windows.Forms.GroupBox) 10 180 '단축키'
        $g3.Size = New-Object System.Drawing.Size(400, 300)
        $keyDown = {
            param($s, $e)
            $e.SuppressKeyPress = $true
            $e.Handled = $true
            $k = $e.KeyCode
            if ($k -eq 'ControlKey' -or $k -eq 'ShiftKey' -or $k -eq 'Menu' -or $k -eq 'LWin' -or $k -eq 'RWin') { return }
            if ($e.Modifiers -eq [System.Windows.Forms.Keys]::None) {
                if ($k -eq 'Delete' -or $k -eq 'Back') { $s.Tag = 'none'; Update-HotBoxText }
                return
            }
            $parts = @()
            if ($e.Control) { $parts += 'Ctrl' }
            if ($e.Alt)     { $parts += 'Alt' }
            if ($e.Shift)   { $parts += 'Shift' }
            $parts += $k.ToString()
            $s.Tag = $parts -join '+'
            Update-HotBoxText
        }
        $y = 24
        foreach ($d in $hotDefs) {
            [void](Add-Ctl $g3 (New-Object System.Windows.Forms.Label) 15 ($y + 3) $d.Label)
            $tb = New-Object System.Windows.Forms.TextBox
            $tb.ReadOnly = $true
            $tb.BackColor = [System.Drawing.Color]::White
            $tb.ShortcutsEnabled = $false
            $tb.Size = New-Object System.Drawing.Size(185, 23)
            $tb.Tag = [string]$cfg['Hot' + $d.Name]
            $tb.Add_KeyDown($keyDown)
            [void](Add-Ctl $g3 $tb 125 $y '')
            $c['tb' + $d.Name] = $tb
            $y += 31
        }
        $btnDef = Add-Ctl $g3 (New-Object System.Windows.Forms.Button) 318 23 '기본값'
        $btnDef.Size = New-Object System.Drawing.Size(70, 28)
        $btnDef.Add_Click({ foreach ($d in $hotDefs) { $script:dlgC['tb' + $d.Name].Tag = '' }; Update-HotBoxText })
        $hint = Add-Ctl $g3 (New-Object System.Windows.Forms.Label) 15 ($y + 2) '상자를 클릭하고 원하는 키 조합을 누르세요. (Delete: 사용 안 함)'
        $hint.ForeColor = [System.Drawing.Color]::Gray
        $c.cbNumKeys = Add-Ctl $g3 (New-Object System.Windows.Forms.CheckBox) 15 ($y + 28) 'Ctrl+Alt+1~9: n번째 탭,  Ctrl+Alt+0: 마지막 탭'
        $c.cbNumKeys.Checked = [bool]$cfg.NumKeys

        $c.cbNums = Add-Ctl $dlg (New-Object System.Windows.Forms.CheckBox) 20 492 '탭에 번호 표시'
        $c.cbNums.Checked = [bool]$cfg.ShowNumbers
        $c.cbReset = Add-Ctl $dlg (New-Object System.Windows.Forms.CheckBox) 20 520 '탭바 크기를 자동 맞춤으로 되돌리기'
        $c.cbHideNo = Add-Ctl $dlg (New-Object System.Windows.Forms.CheckBox) 20 548 '엑셀 창이 하나도 없으면 탭바 숨기기'
        $c.cbHideNo.Checked = [bool]$cfg.HideNoExcel
        $c.cbFront = Add-Ctl $dlg (New-Object System.Windows.Forms.CheckBox) 20 576 '엑셀 창이 앞에 있을 때만 탭바 보이기'
        $c.cbFront.Checked = [bool]$cfg.FrontOnly

        $status = Add-Ctl $dlg (New-Object System.Windows.Forms.Label) 20 608 ''
        $status.AutoSize = $false
        $status.Size = New-Object System.Drawing.Size(390, 36)
        if ($script:hotFail.Count -gt 0) {
            $status.Text = '등록 실패한 단축키: ' + ($script:hotFail -join ', ')
            $status.ForeColor = [System.Drawing.Color]::Firebrick
        } else {
            $status.Text = '단축키 정상 등록됨'
            $status.ForeColor = [System.Drawing.Color]::Gray
        }

        $ok = Add-Ctl $dlg (New-Object System.Windows.Forms.Button) 240 650 '확인'
        $ok.Size = New-Object System.Drawing.Size(80, 28)
        $ok.DialogResult = 'OK'
        $cancel = Add-Ctl $dlg (New-Object System.Windows.Forms.Button) 330 650 '취소'
        $cancel.Size = New-Object System.Drawing.Size(80, 28)
        $cancel.DialogResult = 'Cancel'
        $dlg.AcceptButton = $ok
        $dlg.CancelButton = $cancel

        foreach ($rb in $c.rbPl) { $rb.Add_CheckedChanged({ Update-HotBoxText }) }
        Update-HotBoxText

        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $cfg.MultiRow    = $c.rbMulti.Checked
            $cfg.ShowNumbers = $c.cbNums.Checked
            $cfg.NumKeys     = $c.cbNumKeys.Checked
            $cfg.HideNoExcel = $c.cbHideNo.Checked
            $cfg.FrontOnly   = $c.cbFront.Checked
            Set-TimerSpeed
            foreach ($d in $hotDefs) { $cfg['Hot' + $d.Name] = [string]$c['tb' + $d.Name].Tag }
            $choice = Get-PlacementChoice
            if ($c.cbReset.Checked) {
                if ($choice.StartsWith('D')) { $cfg.DockW = 0 }
                elseif ($choice -eq 'FV') { $cfg.VW = 0; $cfg.VH = 0 } else { $cfg.HW = 0 }
            }
            # 화면 배치가 바뀌었으면 옮기고, 아니면 나머지 설정만 반영
            if (-not (Set-Placement $choice)) {
                Apply-Config $false
                Save-Config
            }
        }
        $dlg.Dispose()
    } finally {
        $script:settingsOpen = $false
        Register-Hotkeys
    }
}

# ---- 빠른 검색 창 ----
$script:sf = $null
$script:sfHandles = New-Object System.Collections.Generic.List[long]

function Update-SearchList {
    $q = $script:sfBox.Text.Trim().ToLower()
    $hits = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $script:disp.Count; $i++) {
        $h = $script:disp[$i]
        $name = Short-Name ([string]$script:titles[$h])
        $low = $name.ToLower()
        $score = -1
        if ($q -eq '' -or $low.Contains($q)) { $score = 0 }
        else {
            # 글자가 순서대로만 들어 있어도 찾기 (예: rcps)
            $pos = 0
            foreach ($ch in $q.ToCharArray()) {
                if ($ch -eq ' ') { continue }
                $pos = $low.IndexOf($ch, $pos)
                if ($pos -lt 0) { break }
                $pos++
            }
            if ($pos -ge 0) { $score = 1 }
        }
        if ($score -ge 0) { $hits.Add([pscustomobject]@{ S = $score; I = $i; H = $h; N = $name }) }
    }
    $script:sfList.BeginUpdate()
    $script:sfList.Items.Clear()
    $script:sfHandles.Clear()
    foreach ($x in @($hits | Sort-Object S, I)) {
        [void]$script:sfList.Items.Add(('{0,3}   {1}' -f ($x.I + 1), $x.N))
        $script:sfHandles.Add([long]$x.H)
    }
    if ($script:sfList.Items.Count -gt 0) { $script:sfList.SelectedIndex = 0 }
    $script:sfList.EndUpdate()
}

function Pick-Search {
    $i = $script:sfList.SelectedIndex
    $script:sf.Hide()
    if ($i -ge 0 -and $i -lt $script:sfHandles.Count) { Select-Excel $script:sfHandles[$i] }
}

function Show-Search {
    Update-Tabs
    if (-not $script:sf) {
        $f = New-Object System.Windows.Forms.Form
        $f.Text = '파일 검색  (Enter: 이동, Esc: 닫기)'
        $f.FormBorderStyle = 'FixedToolWindow'
        $f.StartPosition = 'Manual'
        $f.TopMost = $true
        $f.ShowInTaskbar = $false
        $f.KeyPreview = $true
        $f.Font = New-Object System.Drawing.Font('Malgun Gothic', 10)
        $f.ClientSize = New-Object System.Drawing.Size(460, 300)
        $list = New-Object System.Windows.Forms.ListBox
        $list.Dock = 'Fill'
        $list.IntegralHeight = $false
        $box = New-Object System.Windows.Forms.TextBox
        $box.Dock = 'Top'
        $f.Controls.Add($list)    # Fill을 먼저 넣어야 Top 아래를 채움
        $f.Controls.Add($box)
        $script:sf = $f; $script:sfBox = $box; $script:sfList = $list
        $box.Add_TextChanged({ Update-SearchList })
        $list.Add_MouseClick({ Pick-Search })
        $f.Add_KeyDown({
            param($s, $e)
            $l = $script:sfList
            switch ($e.KeyCode) {
                'Escape' { $e.SuppressKeyPress = $true; $script:sf.Hide() }
                'Return' { $e.SuppressKeyPress = $true; Pick-Search }
                'Down'   { $e.SuppressKeyPress = $true; if ($l.SelectedIndex -lt $l.Items.Count - 1) { $l.SelectedIndex++ } }
                'Up'     { $e.SuppressKeyPress = $true; if ($l.SelectedIndex -gt 0) { $l.SelectedIndex-- } }
            }
        })
        $f.Add_Deactivate({ $script:sf.Hide() })
        $f.Add_FormClosing({
            param($s, $e)
            if ($e.CloseReason -eq 'UserClosing') { $e.Cancel = $true; $script:sf.Hide() }
        })
    }
    $script:sfBox.Text = ''
    Update-SearchList
    $wa = [System.Windows.Forms.Screen]::FromPoint([System.Windows.Forms.Cursor]::Position).WorkingArea
    $script:sf.Location = New-Object System.Drawing.Point([int]($wa.Left + ($wa.Width - $script:sf.Width) / 2), [int]($wa.Top + $wa.Height / 4))
    $script:sf.Show()
    $script:sf.Activate()
    [void][XlWin]::SetForegroundWindow($script:sf.Handle)
    [void]$script:sfBox.Focus()
}

# ---- 화면 배치 (오른쪽 클릭 메뉴, 환경설정 공통) ----
# 'FH' 떠 있기 가로, 'FV' 떠 있기 세로, 'D0'~'D3' 자리 차지 왼쪽/위/오른쪽/아래
function Get-CurrentPlacement {
    if ($cfg.Docked) { return 'D' + [int]$cfg.DockEdge }
    if ($cfg.Vertical) { return 'FV' }
    return 'FH'
}

function Get-PlacementChoice {
    foreach ($rb in $script:dlgC.rbPl) { if ($rb.Checked) { return [string]$rb.Tag } }
    return Get-CurrentPlacement
}

# 바뀌었으면 적용하고 $true
function Set-Placement([string]$pl) {
    if ($pl -eq (Get-CurrentPlacement)) { return $false }
    $wasDock = [bool]$cfg.Docked
    $wasVert = [bool]$cfg.Vertical
    if ($bar.Visible) { Save-Bounds | Out-Null }
    if ($pl.StartsWith('D')) {
        # 지금 탭바가 있는 모니터에 붙임
        $cfg.DockPX = $bar.Left + [int]($bar.Width / 2)
        $cfg.DockPY = $bar.Top + [int]($bar.Height / 2)
        $cfg.DockEdge = [int]$pl.Substring(1)
        $cfg.Docked = $true
        Apply-Config $false | Out-Null
    } else {
        $cfg.Docked = $false
        $cfg.Vertical = ($pl -eq 'FV')
        Apply-Config ($wasDock -or $wasVert -ne [bool]$cfg.Vertical) | Out-Null
    }
    Save-Config | Out-Null
    return $true
}

function New-PlacementMenu {
    $root = New-Object System.Windows.Forms.ToolStripMenuItem('화면 배치')
    $opts = @(
        @('FH', '떠 있기 (항상 위): 가로'), @('FV', '떠 있기 (항상 위): 세로'), @('-', ''),
        @('D0', '자리 차지: 왼쪽'), @('D1', '자리 차지: 위'), @('D2', '자리 차지: 오른쪽'), @('D3', '자리 차지: 아래')
    )
    foreach ($o in $opts) {
        if ($o[0] -eq '-') { [void]$root.DropDownItems.Add('-'); continue }
        $it = $root.DropDownItems.Add($o[1])
        $it.Tag = $o[0]
        $it.Add_Click({ [void](Set-Placement ([string]$this.Tag)) })
    }
    $root.Add_DropDownOpening({
        $cur = Get-CurrentPlacement
        foreach ($it in $this.DropDownItems) {
            if ($it -is [System.Windows.Forms.ToolStripMenuItem]) { $it.Checked = ([string]$it.Tag -eq $cur) }
        }
    })
    return $root
}

# ---- 탭 오른쪽 클릭 메뉴 ----
$tabMenu = New-Object System.Windows.Forms.ContextMenuStrip
$tmGo     = $tabMenu.Items.Add('이 파일로 이동')
$tmPin    = $tabMenu.Items.Add('맨 앞에 고정')
[void]$tabMenu.Items.Add('-')
$tmFolder = $tabMenu.Items.Add('폴더 열기')
$tmCopy   = $tabMenu.Items.Add('전체 경로 복사')
[void]$tabMenu.Items.Add('-')
$tmClose  = $tabMenu.Items.Add('파일 닫기')
[void]$tabMenu.Items.Add('-')
[void]$tabMenu.Items.Add((New-PlacementMenu))

$tmGo.Add_Click({ Select-Excel $script:menuTab })
$tmPin.Add_Click({
    $k = Get-PinKey $script:menuTab
    if (-not $k) { return }
    if ($cfg.Pinned -contains $k) { $cfg.Pinned = @($cfg.Pinned | Where-Object { $_ -ne $k }) }
    else { $cfg.Pinned = @($cfg.Pinned) + $k }
    Save-Config
    Request-Refresh
})
$tmFolder.Add_Click({
    $p = Get-Path $script:menuTab
    if ($p -and $p.Contains('\')) {
        try { Start-Process explorer.exe ('/select,"' + $p + '"') } catch {}
    }
})
$tmCopy.Add_Click({
    $p = Get-Path $script:menuTab
    if (-not $p) { $p = Short-Name ([string]$script:titles[$script:menuTab]) }
    try { [System.Windows.Forms.Clipboard]::SetText($p) } catch {}
})
# 엑셀 창의 X를 누른 것과 같음 (저장 안 했으면 엑셀이 물어봄)
function Close-ExcelFile([long]$h) {
    Select-Excel $h
    [void][XlWin]::PostMessage([IntPtr]$h, 0x0112, [IntPtr]0xF060, [IntPtr]::Zero)   # WM_SYSCOMMAND, SC_CLOSE
}
$tmClose.Add_Click({ Close-ExcelFile $script:menuTab })

$bar.add_TabRightClicked({
    param($s, $e)
    if ($e.Value -ge $script:disp.Count) { return }
    $h = $script:disp[$e.Value]
    $script:menuTab = $h
    $p = Get-Path $h
    $tmFolder.Enabled = [bool]($p -and $p.Contains('\'))
    $tmPin.Text = if ($cfg.Pinned -contains (Get-PinKey $h)) { '고정 해제' } else { '맨 앞에 고정' }
    $tabMenu.Show([System.Windows.Forms.Cursor]::Position)
})

# ---- 트레이 아이콘 ----
function New-TrayIcon {
    $bmp = New-Object System.Drawing.Bitmap 16, 16
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.Clear([System.Drawing.Color]::FromArgb(40, 40, 40))
    $g.FillRectangle((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(33, 115, 70))), 1, 2, 7, 5)
    $g.FillRectangle((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(120, 120, 120))), 9, 2, 6, 5)
    $g.FillRectangle((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(230, 230, 230))), 1, 9, 14, 5)
    $g.Dispose()
    return [System.Drawing.Icon]::FromHandle($bmp.GetHicon())
}

$menu = New-Object System.Windows.Forms.ContextMenuStrip
[void]$menu.Items.Add((New-PlacementMenu))
$miSettings = $menu.Items.Add('환경설정...')
$miToggle   = $menu.Items.Add('탭바 숨기기')
[void]$menu.Items.Add('-')
$miExit     = $menu.Items.Add('종료')
[void]$menu.Items.Add('-')
$miVer = $menu.Items.Add('엑셀탭 v13 (2026-12-24)')
$miVer.Enabled = $false
$miSettings.Add_Click({ Show-Settings })
$miToggle.Add_Click({ Toggle-Bar })
$miExit.Add_Click({ $bar.Close() })
$menu.Add_Opening({ $miToggle.Text = if ($script:userHidden) { '탭바 보이기' } else { '탭바 숨기기' } })

$tray = New-Object System.Windows.Forms.NotifyIcon
$tray.Icon = New-TrayIcon
$tray.Text = '엑셀탭 v13 (더블클릭: 숨기기/보이기)'
$tray.ContextMenuStrip = $menu
$tray.Add_MouseDoubleClick({ Toggle-Bar })
$tray.Visible = $true

$bar.MainMenu = $menu

# ---- 이벤트 연결 ----
$bar.add_TabClicked({
    param($s, $e)
    if ($e.Value -lt $script:disp.Count) { Select-Excel $script:disp[$e.Value] }
})
$bar.add_CloseClicked({ $bar.Close() })
$bar.add_TabCloseClicked({
    param($s, $e)
    if ($e.Value -lt $script:disp.Count) { Close-ExcelFile $script:disp[$e.Value] }
})
$bar.add_BoundsCommitted({ Save-Bounds; Save-Config })
$bar.add_HotkeyPressed({
    param($s, $e)
    switch ($e.Value) {
        1 { Move-Active -1 }
        3 { Move-Active -1 }
        2 { Move-Active 1 }
        4 { Move-Active 1 }
        5 { Go-Previous }
        6 { Show-Search }
        default { if ($e.Value -ge 10 -and $e.Value -le 19) { Go-Tab ($e.Value - 10) } }
    }
})

$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 700
$timer.Add_Tick({ Update-Tabs })

$refreshSoon = New-Object System.Windows.Forms.Timer
$refreshSoon.Interval = 30
$refreshSoon.Add_Tick({ $refreshSoon.Stop(); Update-Tabs })

$refreshLater = New-Object System.Windows.Forms.Timer
$refreshLater.Interval = 250
$refreshLater.Add_Tick({ $refreshLater.Stop(); Update-Tabs })

$bar.Add_FormClosing({ $timer.Stop(); Save-Config })
$bar.Add_FormClosed({
    $tray.Visible = $false
    $tray.Dispose()
    $timer.Dispose()
})

[XlCom]::Start()
Update-Tabs
Apply-Config $true
# 엑셀이 없으면 처음부터 띄우지 않음 (깜빡임, 자리 차지 깜빡임 방지)
$bar.StartHidden = -not $script:wantVisible
if (-not $script:wantVisible) { [XlCom]::Interval = 15000 }
$script:started = $true
Register-Hotkeys
Set-TimerSpeed
$timer.Start()
[System.Windows.Forms.Application]::Run($bar)
$mutex.ReleaseMutex()
