
# =====================================================================
#  TEME: osnova (27: Cer IT svijetla / tamna (3.69.0), tamne i svijetle, macOS; 4.2.0 +12) x boja (akcent, 23) + gotove kombinacije, font i velicina prikaza
# =====================================================================
# Sve boje u XAML-u su DynamicResource, pa promjena teme samo zamijeni cetke u resursima prozora.
# Izbor se pamti u config.ini -> [Izgled] Tema, Akcent, Font, Velicina.
$ThemeBases = [ordered]@{
    # 3.69.0: novi izgled Cer IT (redizajn po nacrtu): svijetle neutralne povrsine, bijele kartice sa tankim okvirom, tamno glavno
    # dugme (u tamnoj temi narandzasto), izabrana stavka menija narandzasto. PrimaryBrush / NavSelTextBrush / GridHeaderBrush su
    # samo u ovim osnovama (ostale teme: glavno dugme u boji akcenta, kao ranije).
    Moderna = @{ Label = 'Cer IT svijetla'; Dark = $false; Caption = 0xFFFFFF; Text = 0x28231F; P = [ordered]@{
        BgBrush = '#F6F7F9'; CardBrush = '#FFFFFF'; CardStrokeBrush = '#E6E8EC'; ControlBrush = '#FFFFFF'
        ControlHoverBrush = '#F2F3F5'; ControlPressedBrush = '#E9EBEE'; ControlStrokeBrush = '#DADDE2'; TextBrush = '#1F2328'
        MutedBrush = '#5F6673'; DisabledBrush = '#A0A6B0'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#14713F'; ErrBrush = '#B42318'; GrayBrush = '#3E4752'; BannerBrush = '#FFFFFF'; RowHoverBrush = '#F7F8FA'
        RowSelectedBrush = '#EEF0F3'; RowAltBrush = '#FCFCFD'; HeaderHoverBrush = '#F2F3F5'; ThumbBrush = '#D3D7DD'
        ThumbHoverBrush = '#A0A6B0'; AppBarBrush = '#FFFFFF'; SidebarBrush = '#FFFFFF'
        InputHoverStrokeBrush = '#BFC4CC'; SaleBrush = '#B42318'; SegTrackBrush = '#EBEDF0'; SegSelBrush = '#FFFFFF'
        SwitchOffBrush = '#DADDE2'; NavSelBrush = '#FFF1E3'; NavSelTextBrush = '#9A4A00'; WarnBrush = '#8A5A00'
        GridHeaderBrush = '#FAFAFB'; PrimaryBrush = '#1F2328'; PrimaryHoverBrush = '#30363E'; PrimaryPressedBrush = '#14171A'
        OnPrimaryBrush = '#FFFFFF' } }
    ModernaTamna = @{ Label = 'Cer IT tamna'; Dark = $true; Caption = 0x221E1B; Text = 0xEDEAE8; P = [ordered]@{
        BgBrush = '#15171A'; CardBrush = '#1E2125'; CardStrokeBrush = '#2C3036'; ControlBrush = '#24282D'
        ControlHoverBrush = '#2B3036'; ControlPressedBrush = '#202328'; ControlStrokeBrush = '#383D44'; TextBrush = '#E8EAED'
        MutedBrush = '#A3AAB4'; DisabledBrush = '#646B75'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#5FD39A'; ErrBrush = '#FF8A80'; GrayBrush = '#3A3F46'; BannerBrush = '#1E2125'; RowHoverBrush = '#23272C'
        RowSelectedBrush = '#2A2F35'; RowAltBrush = '#1B1E22'; HeaderHoverBrush = '#23272C'; ThumbBrush = '#3A3F46'
        ThumbHoverBrush = '#5A616B'; AppBarBrush = '#1B1E22'; SidebarBrush = '#1B1E22'
        InputHoverStrokeBrush = '#4A5058'; SaleBrush = '#FF8A80'; SegTrackBrush = '#15171A'; SegSelBrush = '#2F343B'
        SwitchOffBrush = '#3A3F46'; NavSelBrush = '#3A2A18'; NavSelTextBrush = '#FFB566'; GridHeaderBrush = '#1B1E22' } }
    # 3.34.0: macOS (sadrzaj bijeli / tamni, bocni meni i traka u sivoj, kao Finder i Podesavanja na macOS-u)
    MacSvijetla = @{ Label = 'macOS svijetla'; Dark = $false; Caption = 0xF7F6F6; Text = 0x1F1D1D; P = [ordered]@{
        BgBrush = '#FFFFFF'; CardBrush = '#F5F5F7'; CardStrokeBrush = '#E3E3E8'; ControlBrush = '#FFFFFF'
        ControlHoverBrush = '#EBEBEF'; ControlPressedBrush = '#E0E0E5'; ControlStrokeBrush = '#D1D1D6'; TextBrush = '#1D1D1F'
        MutedBrush = '#6E6E73'; DisabledBrush = '#AEAEB2'; DangerBrush = '#FF3B30'; DangerHoverBrush = '#FF5449'; DangerPressedBrush = '#D92B21'
        OkBrush = '#248A3D'; ErrBrush = '#D70015'; GrayBrush = '#8E8E93'; BannerBrush = '#FFFFFF'; RowHoverBrush = '#EBEBEF'
        RowSelectedBrush = '#DCDCE1'; RowAltBrush = '#EFEFF2'; HeaderHoverBrush = '#EBEBEF'; ThumbBrush = '#C2C2C7'
        ThumbHoverBrush = '#8E8E93'; AppBarBrush = '#F6F6F7'; SidebarBrush = '#F0F0F2'
        InputHoverStrokeBrush = '#BCBCC2'; SaleBrush = '#D70015'; SegTrackBrush = '#E5E5EA'; SegSelBrush = '#FFFFFF'
        SwitchOffBrush = '#E2E2E7'; NavSelBrush = '#DCDCE1' } }
    MacTamna = @{ Label = 'macOS tamna'; Dark = $true; Caption = 0x2D2B2B; Text = 0xF7F5F5; P = [ordered]@{
        BgBrush = '#1E1E1E'; CardBrush = '#28282A'; CardStrokeBrush = '#3A3A3C'; ControlBrush = '#323234'
        ControlHoverBrush = '#3A3A3D'; ControlPressedBrush = '#2A2A2C'; ControlStrokeBrush = '#48484A'; TextBrush = '#F5F5F7'
        MutedBrush = '#98989D'; DisabledBrush = '#636366'; DangerBrush = '#FF453A'; DangerHoverBrush = '#FF6961'; DangerPressedBrush = '#D93A30'
        OkBrush = '#32D74B'; ErrBrush = '#FF6961'; GrayBrush = '#8E8E93'; BannerBrush = '#28282A'; RowHoverBrush = '#323235'
        RowSelectedBrush = '#404043'; RowAltBrush = '#2E2E30'; HeaderHoverBrush = '#323235'; ThumbBrush = '#5A5A5E'
        ThumbHoverBrush = '#8E8E93'; AppBarBrush = '#2B2B2D'; SidebarBrush = '#252527'
        InputHoverStrokeBrush = '#5E5E62'; SaleBrush = '#FF6961'; SegTrackBrush = '#1C1C1E'; SegSelBrush = '#5A5A5E'
        SwitchOffBrush = '#48484A'; NavSelBrush = '#3A3A3D' } }
    Tamna = @{ Label = 'Tamna'; Dark = $true; Caption = 0x1C1818; Text = 0xF5F4F4; P = [ordered]@{
        BgBrush = '#141417'; CardBrush = '#1C1C20'; CardStrokeBrush = '#2C2C32'; ControlBrush = '#24242A'
        ControlHoverBrush = '#2E2E35'; ControlPressedBrush = '#1F1F24'; ControlStrokeBrush = '#3A3A42'; TextBrush = '#F4F4F5'
        MutedBrush = '#A1A1AA'; DisabledBrush = '#6B6B75'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#4ADE80'; ErrBrush = '#F87171'; GrayBrush = '#403F41'; BannerBrush = '#1C1C20'; RowHoverBrush = '#23232A'
        RowSelectedBrush = '#2A2A31'; RowAltBrush = '#18181C'; HeaderHoverBrush = '#23232A'; ThumbBrush = '#3F3F46'
        ThumbHoverBrush = '#5A5A63'; AppBarBrush = '#18181C'; SidebarBrush = '#18181C' } }
    Svijetla = @{ Label = 'Svijetla'; Dark = $false; Caption = 0xFFFFFF; Text = 0x1B1818; P = [ordered]@{
        BgBrush = '#F5F5F7'; CardBrush = '#FFFFFF'; CardStrokeBrush = '#E4E4E7'; ControlBrush = '#FFFFFF'
        ControlHoverBrush = '#F4F4F5'; ControlPressedBrush = '#E8E8EB'; ControlStrokeBrush = '#D4D4D8'; TextBrush = '#18181B'
        MutedBrush = '#52525B'; DisabledBrush = '#A1A1AA'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#15803D'; ErrBrush = '#DC2626'; GrayBrush = '#403F41'; BannerBrush = '#FFFFFF'; RowHoverBrush = '#F6F6F8'
        RowSelectedBrush = '#EDEDF0'; RowAltBrush = '#FAFAFB'; HeaderHoverBrush = '#F4F4F5'; ThumbBrush = '#D4D4D8'
        ThumbHoverBrush = '#A1A1AA'; AppBarBrush = '#FFFFFF'; SidebarBrush = '#FFFFFF' } }
    Ponoc = @{ Label = 'Ponoć'; Dark = $true; Caption = 0x2D1C12; Text = 0xF2ECE8; P = [ordered]@{
        BgBrush = '#0F1623'; CardBrush = '#152033'; CardStrokeBrush = '#22314A'; ControlBrush = '#1A2740'
        ControlHoverBrush = '#22324F'; ControlPressedBrush = '#16223A'; ControlStrokeBrush = '#2D4062'; TextBrush = '#E8ECF2'
        MutedBrush = '#9AA8BD'; DisabledBrush = '#5D6B82'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#4ADE80'; ErrBrush = '#F87171'; GrayBrush = '#2A3A55'; BannerBrush = '#152033'; RowHoverBrush = '#1B2A44'
        RowSelectedBrush = '#21324F'; RowAltBrush = '#121C2D'; HeaderHoverBrush = '#1B2A44'; ThumbBrush = '#2D4062'
        ThumbHoverBrush = '#3F5680'; AppBarBrush = '#121C2D'; SidebarBrush = '#121C2D' } }
    Pijesak = @{ Label = 'Pijesak'; Dark = $false; Caption = 0xF8FDFF; Text = 0x1E2329; P = [ordered]@{
        BgBrush = '#F6F2EA'; CardBrush = '#FFFDF8'; CardStrokeBrush = '#E6DDCB'; ControlBrush = '#FFFDF8'
        ControlHoverBrush = '#F3ECDF'; ControlPressedBrush = '#EAE0CE'; ControlStrokeBrush = '#D8CCB4'; TextBrush = '#29231E'
        MutedBrush = '#6B5F52'; DisabledBrush = '#A89C8C'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#2F7D32'; ErrBrush = '#C62828'; GrayBrush = '#4A433B'; BannerBrush = '#FFFDF8'; RowHoverBrush = '#F7F1E6'
        RowSelectedBrush = '#EFE6D5'; RowAltBrush = '#FBF8F2'; HeaderHoverBrush = '#F3ECDF'; ThumbBrush = '#D8CCB4'
        ThumbHoverBrush = '#B9AA90'; AppBarBrush = '#FFFDF8'; SidebarBrush = '#FFFDF8' } }
    # 3.33.0: nove osnove (Caption / Text = boja trake prozora i teksta u njoj, BGR)
    Ugalj = @{ Label = 'Ugalj (OLED)'; Dark = $true; Caption = 0x0C0A0A; Text = 0xF3F2F2; P = [ordered]@{
        BgBrush = '#000000'; CardBrush = '#0E0E10'; CardStrokeBrush = '#222226'; ControlBrush = '#16161A'
        ControlHoverBrush = '#202025'; ControlPressedBrush = '#111114'; ControlStrokeBrush = '#2E2E34'; TextBrush = '#F2F2F3'
        MutedBrush = '#9A9AA3'; DisabledBrush = '#5F5F68'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#4ADE80'; ErrBrush = '#F87171'; GrayBrush = '#2A2A2F'; BannerBrush = '#0E0E10'; RowHoverBrush = '#17171B'
        RowSelectedBrush = '#1F1F24'; RowAltBrush = '#08080A'; HeaderHoverBrush = '#17171B'; ThumbBrush = '#2E2E34'
        ThumbHoverBrush = '#4A4A52'; AppBarBrush = '#0A0A0C'; SidebarBrush = '#0A0A0C' } }
    Arktik = @{ Label = 'Arktik'; Dark = $true; Caption = 0x3B302B; Text = 0xF4EFEC; P = [ordered]@{
        BgBrush = '#2E3440'; CardBrush = '#343B48'; CardStrokeBrush = '#434C5E'; ControlBrush = '#3B4252'
        ControlHoverBrush = '#434C5E'; ControlPressedBrush = '#353C4A'; ControlStrokeBrush = '#4C566A'; TextBrush = '#ECEFF4'
        MutedBrush = '#AEB8C9'; DisabledBrush = '#6B7487'; DangerBrush = '#BF616A'; DangerHoverBrush = '#CC727A'; DangerPressedBrush = '#A5525A'
        OkBrush = '#A3BE8C'; ErrBrush = '#EC8C95'; GrayBrush = '#4C566A'; BannerBrush = '#343B48'; RowHoverBrush = '#3A4150'
        RowSelectedBrush = '#424A5B'; RowAltBrush = '#313744'; HeaderHoverBrush = '#3A4150'; ThumbBrush = '#4C566A'
        ThumbHoverBrush = '#66718A'; AppBarBrush = '#2B303B'; SidebarBrush = '#2B303B' } }
    Suma = @{ Label = 'Šuma'; Dark = $true; Caption = 0x1B2012; Text = 0xEBF0E6; P = [ordered]@{
        BgBrush = '#0F1A16'; CardBrush = '#15241E'; CardStrokeBrush = '#22362D'; ControlBrush = '#1A2C25'
        ControlHoverBrush = '#223830'; ControlPressedBrush = '#16261F'; ControlStrokeBrush = '#2D4A3E'; TextBrush = '#E6F0EB'
        MutedBrush = '#9BB3A7'; DisabledBrush = '#5E7A6D'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#6EE7A8'; ErrBrush = '#F87171'; GrayBrush = '#2A3F36'; BannerBrush = '#15241E'; RowHoverBrush = '#1B2E26'
        RowSelectedBrush = '#22392F'; RowAltBrush = '#12201B'; HeaderHoverBrush = '#1B2E26'; ThumbBrush = '#2D4A3E'
        ThumbHoverBrush = '#42675A'; AppBarBrush = '#12201B'; SidebarBrush = '#12201B' } }
    Kafa = @{ Label = 'Kafa'; Dark = $true; Caption = 0x15191E; Text = 0xE7EDF3; P = [ordered]@{
        BgBrush = '#1A1512'; CardBrush = '#221C18'; CardStrokeBrush = '#352C25'; ControlBrush = '#2A231E'
        ControlHoverBrush = '#342B25'; ControlPressedBrush = '#241E1A'; ControlStrokeBrush = '#43382F'; TextBrush = '#F3EDE7'
        MutedBrush = '#B3A698'; DisabledBrush = '#75695D'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#86D99A'; ErrBrush = '#F28B82'; GrayBrush = '#3A3029'; BannerBrush = '#221C18'; RowHoverBrush = '#29221D'
        RowSelectedBrush = '#322A24'; RowAltBrush = '#1E1915'; HeaderHoverBrush = '#29221D'; ThumbBrush = '#43382F'
        ThumbHoverBrush = '#5E4F43'; AppBarBrush = '#1E1915'; SidebarBrush = '#1E1915' } }
    Kontrast = @{ Label = 'Visok kontrast'; Dark = $true; Caption = 0x000000; Text = 0xFFFFFF; P = [ordered]@{
        BgBrush = '#000000'; CardBrush = '#000000'; CardStrokeBrush = '#8A8A8A'; ControlBrush = '#000000'
        ControlHoverBrush = '#1A1A1A'; ControlPressedBrush = '#333333'; ControlStrokeBrush = '#C8C8C8'; TextBrush = '#FFFFFF'
        MutedBrush = '#E0E0E0'; DisabledBrush = '#9A9A9A'; DangerBrush = '#D7263D'; DangerHoverBrush = '#F03A52'; DangerPressedBrush = '#B01E31'
        OkBrush = '#3FF23F'; ErrBrush = '#FF6B6B'; GrayBrush = '#333333'; BannerBrush = '#000000'; RowHoverBrush = '#1E1E1E'
        RowSelectedBrush = '#2E2E2E'; RowAltBrush = '#0A0A0A'; HeaderHoverBrush = '#1E1E1E'; ThumbBrush = '#8A8A8A'
        ThumbHoverBrush = '#C8C8C8'; AppBarBrush = '#000000'; SidebarBrush = '#000000' } }
    Magla = @{ Label = 'Magla'; Dark = $false; Caption = 0xFFFFFF; Text = 0x2B2017; P = [ordered]@{
        BgBrush = '#EEF2F6'; CardBrush = '#FFFFFF'; CardStrokeBrush = '#D9E1EA'; ControlBrush = '#FFFFFF'
        ControlHoverBrush = '#F3F6F9'; ControlPressedBrush = '#E6ECF2'; ControlStrokeBrush = '#C7D2DE'; TextBrush = '#17202B'
        MutedBrush = '#4E5D6E'; DisabledBrush = '#9AA7B6'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#15803D'; ErrBrush = '#DC2626'; GrayBrush = '#3A4654'; BannerBrush = '#FFFFFF'; RowHoverBrush = '#F4F7FA'
        RowSelectedBrush = '#E8EEF5'; RowAltBrush = '#F9FBFC'; HeaderHoverBrush = '#F3F6F9'; ThumbBrush = '#C7D2DE'
        ThumbHoverBrush = '#95A4B6'; AppBarBrush = '#FFFFFF'; SidebarBrush = '#FFFFFF' } }
    Lavanda = @{ Label = 'Lavanda'; Dark = $false; Caption = 0xFFFFFF; Text = 0x2E1A1F; P = [ordered]@{
        BgBrush = '#F4F2FA'; CardBrush = '#FFFFFF'; CardStrokeBrush = '#E2DDF0'; ControlBrush = '#FFFFFF'
        ControlHoverBrush = '#F6F4FB'; ControlPressedBrush = '#ECE8F6'; ControlStrokeBrush = '#D2CBE6'; TextBrush = '#1F1A2E'
        MutedBrush = '#5C5470'; DisabledBrush = '#A59EB8'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#15803D'; ErrBrush = '#DC2626'; GrayBrush = '#3F3852'; BannerBrush = '#FFFFFF'; RowHoverBrush = '#F7F5FC'
        RowSelectedBrush = '#EDE9F7'; RowAltBrush = '#FAF9FD'; HeaderHoverBrush = '#F6F4FB'; ThumbBrush = '#D2CBE6'
        ThumbHoverBrush = '#A69DC2'; AppBarBrush = '#FFFFFF'; SidebarBrush = '#FFFFFF' } }
    # 4.2.0: dvanaest novih osnova (7 tamnih, 5 svijetlih) - boje inspirisane poznatim paletama za uredjivace koda, nazivi Cer IT-a
    Ametist = @{ Label = 'Ametist'; Dark = $true; Caption = 0x29171A; Text = 0xF7EAED; P = [ordered]@{
        BgBrush = '#1E1B2E'; CardBrush = '#26223A'; CardStrokeBrush = '#383152'; ControlBrush = '#2C2742'
        ControlHoverBrush = '#353050'; ControlPressedBrush = '#241F37'; ControlStrokeBrush = '#463E66'; TextBrush = '#EDEAF7'
        MutedBrush = '#ABA5C6'; DisabledBrush = '#6E6790'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#6EE7A8'; ErrBrush = '#FF8FA3'; GrayBrush = '#3A3452'; BannerBrush = '#26223A'; RowHoverBrush = '#2B2641'
        RowSelectedBrush = '#342E4C'; RowAltBrush = '#221E34'; HeaderHoverBrush = '#2B2641'; ThumbBrush = '#463E66'
        ThumbHoverBrush = '#62588A'; AppBarBrush = '#1A1729'; SidebarBrush = '#1A1729' } }
    NocGrafit = @{ Label = 'Grafit noć'; Dark = $true; Caption = 0x090401; Text = 0xF3EDE6; P = [ordered]@{
        BgBrush = '#0D1117'; CardBrush = '#161B22'; CardStrokeBrush = '#30363D'; ControlBrush = '#1C2128'
        ControlHoverBrush = '#262C36'; ControlPressedBrush = '#171B21'; ControlStrokeBrush = '#3D444D'; TextBrush = '#E6EDF3'
        MutedBrush = '#9DA5AE'; DisabledBrush = '#5C636B'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#56D364'; ErrBrush = '#FF7B72'; GrayBrush = '#30363D'; BannerBrush = '#161B22'; RowHoverBrush = '#1C2128'
        RowSelectedBrush = '#232A33'; RowAltBrush = '#12171E'; HeaderHoverBrush = '#1C2128'; ThumbBrush = '#30363D'
        ThumbHoverBrush = '#4A525C'; AppBarBrush = '#010409'; SidebarBrush = '#010409' } }
    Jantar = @{ Label = 'Jantar'; Dark = $true; Caption = 0x1C1B19; Text = 0xB2DBEB; P = [ordered]@{
        BgBrush = '#1D2021'; CardBrush = '#282828'; CardStrokeBrush = '#3C3836'; ControlBrush = '#32302F'
        ControlHoverBrush = '#3C3836'; ControlPressedBrush = '#2A2827'; ControlStrokeBrush = '#504945'; TextBrush = '#EBDBB2'
        MutedBrush = '#C2B49A'; DisabledBrush = '#7C6F64'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#B8BB26'; ErrBrush = '#FB6A5A'; GrayBrush = '#3C3836'; BannerBrush = '#282828'; RowHoverBrush = '#2E2C2B'
        RowSelectedBrush = '#3A3735'; RowAltBrush = '#242222'; HeaderHoverBrush = '#2E2C2B'; ThumbBrush = '#504945'
        ThumbHoverBrush = '#665C54'; AppBarBrush = '#191B1C'; SidebarBrush = '#191B1C' } }
    Moka = @{ Label = 'Moka'; Dark = $true; Caption = 0x251818; Text = 0xF4D6CD; P = [ordered]@{
        BgBrush = '#1E1E2E'; CardBrush = '#252537'; CardStrokeBrush = '#363749'; ControlBrush = '#2A2B3D'
        ControlHoverBrush = '#313244'; ControlPressedBrush = '#26273A'; ControlStrokeBrush = '#45475A'; TextBrush = '#CDD6F4'
        MutedBrush = '#A6ADC8'; DisabledBrush = '#6C7086'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#A6E3A1'; ErrBrush = '#F38BA8'; GrayBrush = '#313244'; BannerBrush = '#252537'; RowHoverBrush = '#2A2B3D'
        RowSelectedBrush = '#313244'; RowAltBrush = '#222232'; HeaderHoverBrush = '#2A2B3D'; ThumbBrush = '#45475A'
        ThumbHoverBrush = '#585B70'; AppBarBrush = '#181825'; SidebarBrush = '#181825' } }
    Neon = @{ Label = 'Neon noć'; Dark = $true; Caption = 0x1E1616; Text = 0xF5CAC0; P = [ordered]@{
        BgBrush = '#1A1B26'; CardBrush = '#1F2335'; CardStrokeBrush = '#2F3549'; ControlBrush = '#24283B'
        ControlHoverBrush = '#2C3150'; ControlPressedBrush = '#20243A'; ControlStrokeBrush = '#3B4261'; TextBrush = '#C0CAF5'
        MutedBrush = '#9AA5CE'; DisabledBrush = '#565F89'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#9ECE6A'; ErrBrush = '#F7768E'; GrayBrush = '#2F3549'; BannerBrush = '#1F2335'; RowHoverBrush = '#232738'
        RowSelectedBrush = '#2B3048'; RowAltBrush = '#1C1E2B'; HeaderHoverBrush = '#232738'; ThumbBrush = '#3B4261'
        ThumbHoverBrush = '#545C7E'; AppBarBrush = '#16161E'; SidebarBrush = '#16161E' } }
    SolarTamna = @{ Label = 'Solarna tamna'; Dark = $true; Caption = 0x2F2500; Text = 0xD5E8EE; P = [ordered]@{
        BgBrush = '#002B36'; CardBrush = '#073642'; CardStrokeBrush = '#124D5B'; ControlBrush = '#0A3D4A'
        ControlHoverBrush = '#11495A'; ControlPressedBrush = '#08323D'; ControlStrokeBrush = '#1C5969'; TextBrush = '#EEE8D5'
        MutedBrush = '#A3B0B0'; DisabledBrush = '#5F777E'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#A3B83A'; ErrBrush = '#F0716B'; GrayBrush = '#0E4A57'; BannerBrush = '#073642'; RowHoverBrush = '#0A3A47'
        RowSelectedBrush = '#0F4553'; RowAltBrush = '#022F3B'; HeaderHoverBrush = '#0A3A47'; ThumbBrush = '#1C5969'
        ThumbHoverBrush = '#2C6F80'; AppBarBrush = '#00252F'; SidebarBrush = '#00252F' } }
    Vino = @{ Label = 'Vino'; Dark = $true; Caption = 0x120F16; Text = 0xECE9F3; P = [ordered]@{
        BgBrush = '#1A1215'; CardBrush = '#23181C'; CardStrokeBrush = '#3A252C'; ControlBrush = '#2B1D22'
        ControlHoverBrush = '#36252B'; ControlPressedBrush = '#24191D'; ControlStrokeBrush = '#4A2F37'; TextBrush = '#F3E9EC'
        MutedBrush = '#BFA8AF'; DisabledBrush = '#7A626A'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#7FD99B'; ErrBrush = '#FF8A8A'; GrayBrush = '#3A2A2F'; BannerBrush = '#23181C'; RowHoverBrush = '#2A1D21'
        RowSelectedBrush = '#34242A'; RowAltBrush = '#1E1518'; HeaderHoverBrush = '#2A1D21'; ThumbBrush = '#4A2F37'
        ThumbHoverBrush = '#6A4650'; AppBarBrush = '#160F12'; SidebarBrush = '#160F12' } }
    SolarSvijetla = @{ Label = 'Solarna svijetla'; Dark = $false; Caption = 0xEFFBFF; Text = 0x423607; P = [ordered]@{
        BgBrush = '#FDF6E3'; CardBrush = '#FFFBEF'; CardStrokeBrush = '#E9E1C8'; ControlBrush = '#FFFBEF'
        ControlHoverBrush = '#F5EDD6'; ControlPressedBrush = '#EEE5CA'; ControlStrokeBrush = '#DDD3B6'; TextBrush = '#073642'
        MutedBrush = '#4F5F64'; DisabledBrush = '#9AA39A'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#5F7A00'; ErrBrush = '#C2311F'; GrayBrush = '#4C5A5E'; BannerBrush = '#FFFBEF'; RowHoverBrush = '#F8F1DC'
        RowSelectedBrush = '#F0E7CE'; RowAltBrush = '#FCF8EC'; HeaderHoverBrush = '#F5EDD6'; ThumbBrush = '#DDD3B6'
        ThumbHoverBrush = '#B8AE90'; AppBarBrush = '#FFFBEF'; SidebarBrush = '#FFFBEF' } }
    Latte = @{ Label = 'Latte'; Dark = $false; Caption = 0xEFE9E6; Text = 0x694F4C; P = [ordered]@{
        BgBrush = '#EFF1F5'; CardBrush = '#FFFFFF'; CardStrokeBrush = '#DCE0E8'; ControlBrush = '#FFFFFF'
        ControlHoverBrush = '#F2F4F8'; ControlPressedBrush = '#E6E9EF'; ControlStrokeBrush = '#CCD0DA'; TextBrush = '#4C4F69'
        MutedBrush = '#5C5F77'; DisabledBrush = '#9CA0B0'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#40A02B'; ErrBrush = '#D20F39'; GrayBrush = '#5C5F77'; BannerBrush = '#FFFFFF'; RowHoverBrush = '#F4F5F9'
        RowSelectedBrush = '#E9ECF2'; RowAltBrush = '#F8F9FB'; HeaderHoverBrush = '#F2F4F8'; ThumbBrush = '#CCD0DA'
        ThumbHoverBrush = '#9CA0B0'; AppBarBrush = '#E6E9EF'; SidebarBrush = '#E6E9EF' } }
    Menta = @{ Label = 'Menta'; Dark = $false; Caption = 0xFFFFFF; Text = 0x1D2415; P = [ordered]@{
        BgBrush = '#F1F7F4'; CardBrush = '#FFFFFF'; CardStrokeBrush = '#D8E8E0'; ControlBrush = '#FFFFFF'
        ControlHoverBrush = '#F2F8F5'; ControlPressedBrush = '#E4F0EA'; ControlStrokeBrush = '#C5DDD1'; TextBrush = '#15241D'
        MutedBrush = '#4B6157'; DisabledBrush = '#98ADA3'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#15803D'; ErrBrush = '#DC2626'; GrayBrush = '#34483F'; BannerBrush = '#FFFFFF'; RowHoverBrush = '#F3F9F6'
        RowSelectedBrush = '#E6F2EC'; RowAltBrush = '#F9FCFA'; HeaderHoverBrush = '#F2F8F5'; ThumbBrush = '#C5DDD1'
        ThumbHoverBrush = '#8FB3A1'; AppBarBrush = '#FFFFFF'; SidebarBrush = '#FFFFFF' } }
    Breskva = @{ Label = 'Breskva'; Dark = $false; Caption = 0xFFFFFF; Text = 0x171D2B; P = [ordered]@{
        BgBrush = '#FBF3EE'; CardBrush = '#FFFFFF'; CardStrokeBrush = '#F0DED3'; ControlBrush = '#FFFFFF'
        ControlHoverBrush = '#FCF5F0'; ControlPressedBrush = '#F6E8DF'; ControlStrokeBrush = '#E8CFC0'; TextBrush = '#2B1D17'
        MutedBrush = '#6E564B'; DisabledBrush = '#B39C90'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#2F7D32'; ErrBrush = '#C62828'; GrayBrush = '#4F3D35'; BannerBrush = '#FFFFFF'; RowHoverBrush = '#FDF7F3'
        RowSelectedBrush = '#F7EAE2'; RowAltBrush = '#FEFAF8'; HeaderHoverBrush = '#FCF5F0'; ThumbBrush = '#E8CFC0'
        ThumbHoverBrush = '#C9A592'; AppBarBrush = '#FFFFFF'; SidebarBrush = '#FFFFFF' } }
    Nebo = @{ Label = 'Nebo'; Dark = $false; Caption = 0xFFFFFF; Text = 0x2E1E0F; P = [ordered]@{
        BgBrush = '#EEF5FC'; CardBrush = '#FFFFFF'; CardStrokeBrush = '#D6E4F2'; ControlBrush = '#FFFFFF'
        ControlHoverBrush = '#F1F7FD'; ControlPressedBrush = '#E2EDF8'; ControlStrokeBrush = '#C3D6EA'; TextBrush = '#0F1E2E'
        MutedBrush = '#47596D'; DisabledBrush = '#93A5B8'; DangerBrush = '#C8333E'; DangerHoverBrush = '#DE4A55'; DangerPressedBrush = '#A82A34'
        OkBrush = '#15803D'; ErrBrush = '#DC2626'; GrayBrush = '#33465A'; BannerBrush = '#FFFFFF'; RowHoverBrush = '#F2F8FD'
        RowSelectedBrush = '#E3EEF9'; RowAltBrush = '#F8FBFE'; HeaderHoverBrush = '#F1F7FD'; ThumbBrush = '#C3D6EA'
        ThumbHoverBrush = '#8FAACA'; AppBarBrush = '#FFFFFF'; SidebarBrush = '#FFFFFF' } }
}
# Boje (akcent): A = osnovna, H = hover, Pr = pritisnuto, On = tekst na akcentu, TD / TL = tekst u akcentu (tamna / svijetla
# osnova), CD / CL = oznaceni red u tabeli (tamna / svijetla)
$ThemeAccents = [ordered]@{
    MacPlava   = @{ Label = 'macOS plava';        A = '#007AFF'; H = '#1A88FF'; Pr = '#0063D1'; On = '#FFFFFF'; TD = '#4DA3FF'; TL = '#0066D6'; CD = '#123156'; CL = '#DCEBFF'; L2 = '#5856D6' }
    Cerovo     = @{ Label = 'Cerovo narandžasta'; A = '#F7931D'; H = '#FFA43F'; Pr = '#D97F0F'; On = '#1A1209'; TD = '#FFA94D'; TL = '#B35C00'; CD = '#3B2913'; CL = '#FFE9CF'; L2 = '#FF6B3D' }
    Plava      = @{ Label = 'Plava';              A = '#2F80ED'; H = '#4A93F2'; Pr = '#1F66C6'; On = '#FFFFFF'; TD = '#6CA8FF'; TL = '#1D5FBF'; CD = '#16273F'; CL = '#DCEAFE'; L2 = '#5B6CF0' }
    Zelena     = @{ Label = 'Zelena';             A = '#22A06B'; H = '#34B47E'; Pr = '#188457'; On = '#FFFFFF'; TD = '#4FD39A'; TL = '#16794F'; CD = '#13301F'; CL = '#D7F5E6'; L2 = '#1FB5A0' }
    Ljubicasta = @{ Label = 'Ljubičasta';         A = '#8B5CF6'; H = '#9D74F8'; Pr = '#7341E0'; On = '#FFFFFF'; TD = '#B49BFF'; TL = '#6435D1'; CD = '#2A1F45'; CL = '#ECE5FF'; L2 = '#D35CF6' }
    Crvena     = @{ Label = 'Crvena';             A = '#E0434F'; H = '#E95E69'; Pr = '#C2303C'; On = '#FFFFFF'; TD = '#FF7A83'; TL = '#B3242F'; CD = '#3D1A1E'; CL = '#FDE2E4'; L2 = '#F0754A' }
    Tirkizna   = @{ Label = 'Tirkizna';           A = '#0EA5A4'; H = '#1DBAB9'; Pr = '#0B8584'; On = '#FFFFFF'; TD = '#3FD1CF'; TL = '#0A7574'; CD = '#11302F'; CL = '#D5F5F4'; L2 = '#2F80ED' }
    Grafit     = @{ Label = 'Grafit';             A = '#64748B'; H = '#7A8AA1'; Pr = '#4F5D72'; On = '#FFFFFF'; TD = '#A7B4C6'; TL = '#475569'; CD = '#262B33'; CL = '#E5E9F0'; L2 = '#94A3B8' }
    # 3.33.0
    Zlatna     = @{ Label = 'Zlatna';             A = '#E5A50A'; H = '#F0B429'; Pr = '#C48A00'; On = '#1A1405'; TD = '#FFC94D'; TL = '#8A6100'; CD = '#3A2E10'; CL = '#FFF1CC'; L2 = '#F59E0B' }
    Bakar      = @{ Label = 'Bakar';              A = '#B87333'; H = '#C98745'; Pr = '#9C5F27'; On = '#FFFFFF'; TD = '#E3A46B'; TL = '#8A5420'; CD = '#33241A'; CL = '#F6E6D6'; L2 = '#D9822B' }
    Koralna    = @{ Label = 'Koralna';            A = '#F76B4F'; H = '#FA8469'; Pr = '#DB543A'; On = '#FFFFFF'; TD = '#FF9580'; TL = '#B63E25'; CD = '#3D211A'; CL = '#FFE4DD'; L2 = '#F7931D' }
    Roze       = @{ Label = 'Roze';               A = '#E64980'; H = '#EE6A97'; Pr = '#C93A6C'; On = '#FFFFFF'; TD = '#FF85AE'; TL = '#B02A5B'; CD = '#3D1A28'; CL = '#FDE2EC'; L2 = '#BE4BDB' }
    Indigo     = @{ Label = 'Indigo';             A = '#4F46E5'; H = '#6366F1'; Pr = '#4338CA'; On = '#FFFFFF'; TD = '#8B8DFF'; TL = '#3F37C9'; CD = '#1F1D45'; CL = '#E0E0FF'; L2 = '#8B5CF6' }
    Nebo       = @{ Label = 'Nebo';               A = '#0EA5E9'; H = '#38BDF8'; Pr = '#0284C7'; On = '#FFFFFF'; TD = '#5CC8FF'; TL = '#0369A1'; CD = '#0F2A3A'; CL = '#DCF2FD'; L2 = '#22D3EE' }
    Limeta     = @{ Label = 'Limeta';             A = '#65A30D'; H = '#7CB518'; Pr = '#4D7C0F'; On = '#FFFFFF'; TD = '#A3E635'; TL = '#3F6212'; CD = '#22300F'; CL = '#ECFCCB'; L2 = '#22A06B' }
    # 3.72.0
    Bordo      = @{ Label = 'Bordo';              A = '#9F1239'; H = '#B4234B'; Pr = '#85102F'; On = '#FFFFFF'; TD = '#F27A96'; TL = '#881337'; CD = '#3A1520'; CL = '#FCE4EA'; L2 = '#E0434F' }
    Magenta    = @{ Label = 'Magenta';            A = '#C026D3'; H = '#D046E2'; Pr = '#A21CAF'; On = '#FFFFFF'; TD = '#E879F9'; TL = '#A21CAF'; CD = '#36163B'; CL = '#FAE3FC'; L2 = '#8B5CF6' }
    Ponocna    = @{ Label = 'Ponoćna plava';      A = '#1E40AF'; H = '#2D52C7'; Pr = '#1E3A8A'; On = '#FFFFFF'; TD = '#7EA2FF'; TL = '#1E3A8A'; CD = '#141F3D'; CL = '#DDE5FB'; L2 = '#0EA5E9' }
    Cokolada   = @{ Label = 'Čokolada';           A = '#8B5A2B'; H = '#9F6B39'; Pr = '#734920'; On = '#FFFFFF'; TD = '#D9A36F'; TL = '#6B4220'; CD = '#2F2218'; CL = '#F3E6D8'; L2 = '#B87333' }
    Maslinasta = @{ Label = 'Maslinasta';         A = '#6B8E23'; H = '#7DA22E'; Pr = '#577519'; On = '#FFFFFF'; TD = '#B5D46A'; TL = '#4F6B16'; CD = '#262E14'; CL = '#EEF5DC'; L2 = '#22A06B' }
    Lavanda    = @{ Label = 'Lavanda';            A = '#9B87F5'; H = '#AC9BF7'; Pr = '#8270E8'; On = '#17123A'; TD = '#C3B6FF'; TL = '#6D5BD0'; CD = '#24203F'; CL = '#EFEBFF'; L2 = '#E64980' }

    # 4.2.0
    Smaragd    = @{ Label = 'Smaragd';            A = '#059669'; H = '#10A877'; Pr = '#047857'; On = '#FFFFFF'; TD = '#34D399'; TL = '#047857'; CD = '#0F2E25'; CL = '#D1FAE5'; L2 = '#0EA5A4' }
    Okean      = @{ Label = 'Okean';              A = '#0E7490'; H = '#1888A6'; Pr = '#0B5F77'; On = '#FFFFFF'; TD = '#4FC3E0'; TL = '#0E6178'; CD = '#0E2A33'; CL = '#D5F1F8'; L2 = '#2F80ED' }
}
# Gotove kombinacije (3.33.0): osnova + boja jednim klikom (Podesavanja - Izgled)
$ThemePresets = [ordered]@{
    Moderna   = @{ Label = 'Cer IT svijetla'; Base = 'Moderna';      Accent = 'Cerovo' }       # 3.69.0: novi izgled
    ModernaNoc = @{ Label = 'Cer IT tamna';   Base = 'ModernaTamna'; Accent = 'Cerovo' }
    MacDan    = @{ Label = 'macOS svijetla'; Base = 'MacSvijetla'; Accent = 'MacPlava' }
    MacNoc    = @{ Label = 'macOS tamna';    Base = 'MacTamna';    Accent = 'MacPlava' }
    Klasik    = @{ Label = 'Cerovo klasik';  Base = 'Tamna';    Accent = 'Cerovo' }
    Dan       = @{ Label = 'Dan';            Base = 'Svijetla'; Accent = 'Plava' }
    Okean     = @{ Label = 'Okean';          Base = 'Ponoc';    Accent = 'Tirkizna' }
    Nord      = @{ Label = 'Nord';           Base = 'Arktik';   Accent = 'Nebo' }
    Suma      = @{ Label = 'Šuma';           Base = 'Suma';     Accent = 'Limeta' }
    Espresso  = @{ Label = 'Espresso';       Base = 'Kafa';     Accent = 'Bakar' }
    Pustinja  = @{ Label = 'Pustinja';       Base = 'Pijesak';  Accent = 'Koralna' }
    Lavanda   = @{ Label = 'Lavanda';        Base = 'Lavanda';  Accent = 'Ljubicasta' }
    Magla     = @{ Label = 'Jutarnja magla'; Base = 'Magla';    Accent = 'Indigo' }
    Oled      = @{ Label = 'Noć (OLED)';     Base = 'Ugalj';    Accent = 'Cerovo' }
    Ruza      = @{ Label = 'Ruža';           Base = 'Svijetla'; Accent = 'Roze' }
    Kontrast  = @{ Label = 'Visok kontrast'; Base = 'Kontrast'; Accent = 'Zlatna' }

    # 4.2.0: nove osnove
    Ametist   = @{ Label = 'Ametist';        Base = 'Ametist';       Accent = 'Magenta' }
    GrafitNoc = @{ Label = 'Grafit noć';     Base = 'NocGrafit';     Accent = 'Plava' }
    Jantar    = @{ Label = 'Jantar';         Base = 'Jantar';        Accent = 'Zlatna' }
    Moka      = @{ Label = 'Moka';           Base = 'Moka';          Accent = 'Lavanda' }
    Neon      = @{ Label = 'Neon noć';       Base = 'Neon';          Accent = 'Indigo' }
    SolarNoc  = @{ Label = 'Solarna noć';    Base = 'SolarTamna';    Accent = 'Nebo' }
    Vino      = @{ Label = 'Vino';           Base = 'Vino';          Accent = 'Koralna' }
    SolarDan  = @{ Label = 'Solarni dan';    Base = 'SolarSvijetla'; Accent = 'Bakar' }
    Latte     = @{ Label = 'Latte';          Base = 'Latte';         Accent = 'Ljubicasta' }
    Menta     = @{ Label = 'Menta';          Base = 'Menta';         Accent = 'Smaragd' }
    Breskva   = @{ Label = 'Breskva';        Base = 'Breskva';       Accent = 'Koralna' }
    Nebo      = @{ Label = 'Vedro nebo';     Base = 'Nebo';          Accent = 'Okean' }
}
$ThemeFonts = [ordered]@{
    'macOS' = 'SF Pro / Inter (macOS, podrazumijevano)'
    'Segoe UI Variable Text, Segoe UI' = 'Segoe UI Variable (Windows)'
    'Segoe UI' = 'Segoe UI'; 'Calibri' = 'Calibri'; 'Arial' = 'Arial'; 'Verdana' = 'Verdana'; 'Tahoma' = 'Tahoma'
    'Bahnschrift' = 'Bahnschrift'; 'Candara' = 'Candara'; 'Corbel' = 'Corbel'
}
$ThemeZooms = @(90, 100, 110, 120, 130)

# ---------- Font aplikacije 'macOS' (3.34.0): SF Pro ako je instaliran, inace ugradjeni Inter ----------
# Appleov SF Pro se ne smije isporucivati uz aplikacije za Windows (licenca), pa je ugradjen Inter (SIL Open Font License 1.1,
# resursi\Inter-OFL.txt; latinica sa c, c, z, s, dj) - font istog karaktera i proporcija. Fajlovi se jednom raspakuju u
# %LOCALAPPDATA%\CerIT\Fontovi\Inter-4.1 i ucitavaju odatle (bez instaliranja u Windows i bez administratorskih prava).
$MacFontSpec = 'SF Pro Text, SF Pro, ./#Inter, Segoe UI Variable Text, Segoe UI'
function Initialize-AppFont {
    if ($state.FontTried) { return $state.FontDir }
    $state.FontTried = $true
    $base = $env:LOCALAPPDATA; if (-not $base) { $base = [IO.Path]::GetTempPath() }
    $dir = Join-Path $base 'CerIT\Fontovi\Inter-4.1'
    try {
        if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        $files = [ordered]@{
            'Inter-Regular.ttf'  = { Get-CerBase64 'resursi\Inter-Regular.ttf' }
            'Inter-SemiBold.ttf' = { Get-CerBase64 'resursi\Inter-SemiBold.ttf' }
            'Inter-Bold.ttf'     = { Get-CerBase64 'resursi\Inter-Bold.ttf' }
        }
        $ok = 0
        foreach ($n in $files.Keys) {
            $p = Join-Path $dir $n
            try {
                $bytes = [Convert]::FromBase64String([string](& $files[$n]))
                $cur = $(if (Test-Path -LiteralPath $p) { (Get-Item -LiteralPath $p).Length } else { -1 })
                if ($cur -ne $bytes.Length) {
                    $tmp = $p + '.tmp'
                    [IO.File]::WriteAllBytes($tmp, $bytes)
                    Move-Item -LiteralPath $tmp -Destination $p -Force
                }
                $ok++
            } catch { if (Test-Path -LiteralPath $p) { $ok++ } }          # fajl zakljucan (drugi prozor aplikacije ga koristi)
        }
        $lic = Join-Path $dir 'OFL.txt'
        if (-not (Test-Path -LiteralPath $lic)) { try { [IO.File]::WriteAllText($lic, (Get-CerText 'resursi\Inter-OFL.txt'), [Text.Encoding]::UTF8) } catch { } }
        if ($ok -eq $files.Count) { $state.FontDir = $dir }
    } catch { $state.FontDir = $null }
    return $state.FontDir
}
# FontFamily za izabrani font ('macOS' = SF Pro / Inter sa rezervom Segoe UI za znakove kojih nema)
function Get-AppFontFamily([string]$name) {
    if ($name -and $name -ne 'macOS') { return [System.Windows.Media.FontFamily]::new($name) }
    if ($null -eq $state.MacFontFamily) {
        $ff = $null
        $dir = Initialize-AppFont
        if ($dir) {
            try { $ff = [System.Windows.Media.FontFamily]::new([Uri]::new($dir.TrimEnd('\') + '\'), $MacFontSpec) } catch { $ff = $null }
        }
        if ($null -eq $ff) { $ff = [System.Windows.Media.FontFamily]::new('SF Pro Text, SF Pro, Segoe UI Variable Text, Segoe UI') }
        $state.MacFontFamily = $ff
    }
    return $state.MacFontFamily
}

# Da li je trenutna osnova tamna
function Test-ThemeDark { return [bool]$ThemeBases[$state.Theme].Dark }

# Mjesavina dvije boje '#RRGGBB' (k = 0 -> prva, 1 -> druga)
function Get-MixColor([string]$c1, [string]$c2, [double]$k) {
    $x = @(1, 3, 5 | ForEach-Object { [Convert]::ToInt32($c1.Substring($_, 2), 16) })
    $y = @(1, 3, 5 | ForEach-Object { [Convert]::ToInt32($c2.Substring($_, 2), 16) })
    return '#' + ((0, 1, 2 | ForEach-Object { '{0:X2}' -f [int][Math]::Round($x[$_] + ($y[$_] - $x[$_]) * $k) }) -join '')
}

# ---------- 4.0.0: Windows 11 Fluent stil standardnih kontrola (PowerShell 7.6 / .NET 10, PresentationFramework.Fluent) ----------
# Podesavanja - Izgled - Stil kontrola (config.ini [Izgled] Kontrole = FLUENT; prazno = Cer IT). Iz Microsoftovog Fluent rjecnika
# (svijetli / tamni prema temi) uzimaju se boje, cetke, imenovani stilovi i podrazumijevani stilovi kontrola sa spiska ispod; prozori,
# tekst i tabele (filter u zaglavlju kolone) ostaju Cer IT, kao i polja i dugmad sa imenovanim stilom Cer IT-a. Akcent Fluent-a
# (inace boja Windowsa) dobija boju akcenta Cer IT-a. Rjecnik ide u resurse aplikacije poslije stilova Cer IT-a, pa ima prednost.
$CerFluentTypes = @('Button', 'RepeatButton', 'ToggleButton', 'TextBox', 'PasswordBox', 'RichTextBox', 'CheckBox', 'RadioButton', 'ComboBox',
                    'ComboBoxItem', 'ScrollBar', 'ScrollViewer', 'Slider', 'ProgressBar', 'ToolTip', 'ContextMenu', 'MenuItem', 'Menu', 'Separator',
                    'TabControl', 'TabItem', 'ListBox', 'ListBoxItem', 'ListView', 'ListViewItem', 'Calendar', 'DatePicker', 'DatePickerTextBox',
                    'Expander', 'GroupBox', 'TreeView', 'TreeViewItem', 'GridSplitter', 'Hyperlink', 'StatusBar', 'StatusBarItem')
function Update-CerFluent {
    $app = [System.Windows.Application]::Current
    $mds = $(if ($null -ne $app) { $app.Resources.MergedDictionaries } else { $null })
    if (-not $state.FluentWant) {
        if ($null -ne $state.FluentRd -and $null -ne $mds) { [void]$mds.Remove($state.FluentRd); $state.FluentRd = $null }
        $state.FluentKey = ''; $state.FluentErr = ''
        return
    }
    $mode = $(if (Test-ThemeDark) { 'Dark' } else { 'Light' })
    $acc = ''; try { $acc = [string]$ThemeAccents[$state.Accent].A } catch { $acc = '' }
    $key = $mode + '|' + $acc
    if ($state.FluentKey -eq $key) { return }
    $state.FluentKey = $key                                                     # i poslije greske: ne pokusava za svaki prozor
    try {
        if ($PSVersionTable.PSEdition -ne 'Core') { throw 'Fluent stil postoji samo u PowerShellu 7.6 (.NET 10).' }
        # 4.1.0: stilovi Cer IT-a moraju biti u resursima aplikacije - inace su u svakom prozoru i imaju prednost pred Fluent-om
        if ($null -eq $app -or -not $SharedStyles) { throw 'stilovi Cer IT-a nisu u resursima aplikacije (pokretanje.log: stilovi po prozoru), pa Fluent ne bi imao prednost.' }
        Add-Type -AssemblyName PresentationFramework.Fluent -ErrorAction Stop
        $src = [System.Windows.ResourceDictionary]::new()
        $src.Source = [System.Uri]::new("pack://application:,,,/PresentationFramework.Fluent;component/Themes/Fluent.$mode.xaml", [System.UriKind]::Absolute)
        $rd = [System.Windows.ResourceDictionary]::new()
        $nT = 0; $nK = 0; $nBad = 0; $types = New-Object System.Collections.ArrayList
        foreach ($k0 in @($src.Keys)) {
            try {
                $k = $k0.psobject.BaseObject
                if ($k -is [type] -and $CerFluentTypes -notcontains $k.Name) { continue }
                $v = $src[$k]
                if ($null -eq $v) { continue }
                $rd[$k] = $v.psobject.BaseObject
                if ($k -is [type]) { $nT++; [void]$types.Add($k.Name) } else { $nK++ }
            } catch { $nBad++ }
        }
        if ($nT -eq 0) { throw "u Fluent rjecniku nema stilova kontrola (kljuceva: $(@($src.Keys).Count))." }
        # 4.1.0: i imenovani stilovi Cer IT-a za glavna dugmad i viseredna polja (vaze za prozore otvorene poslije ovoga)
        $cnt = @{ R = 0 }
        $mk = {
            param([string]$name, [type]$t, [string]$baseKey, $setters)
            try {
                $base = $src[$baseKey]
                if ($null -eq $base) { return }
                $st = [System.Windows.Style]::new($t, $base.psobject.BaseObject)
                foreach ($x in @($setters)) { [void]$st.Setters.Add([System.Windows.Setter]::new($x[0], $x[1])) }
                $rd[$name] = $st
                $cnt.R++
            } catch { }
        }
        & $mk 'AccentButton' ([System.Windows.Controls.Button]) 'AccentButtonStyle' @()
        & $mk 'BtnBase' ([System.Windows.Controls.Button]) 'DefaultButtonStyle' @()
        & $mk 'MultiLineBox' ([System.Windows.Controls.TextBox]) 'DefaultTextBoxStyle' @(
            , @([System.Windows.Controls.TextBox]::AcceptsReturnProperty, $true)
            , @([System.Windows.Controls.TextBox]::TextWrappingProperty, [System.Windows.TextWrapping]::Wrap)
            , @([System.Windows.Controls.Control]::VerticalContentAlignmentProperty, [System.Windows.VerticalAlignment]::Top)
            , @([System.Windows.Controls.ScrollViewer]::VerticalScrollBarVisibilityProperty, [System.Windows.Controls.ScrollBarVisibility]::Auto))
        $nR = [int]$cnt.R
        if ($acc -match '^#[0-9A-Fa-f]{6}$') { Set-CerFluentAccent $rd $acc }
        if ($null -ne $state.FluentRd) { [void]$mds.Remove($state.FluentRd) }
        $mds.Add($rd)
        $state.FluentRd = $rd; $state.FluentErr = ''; $state.FluentCount = $nT; $state.FluentRepl = $nR
        try { Write-AuditLog ("FLUENT  ucitan ($mode): $nT stilova kontrola (" + (($types | Sort-Object -Unique) -join ', ') + "), $nK resursa, $nR zamjena stilova Cer IT-a" + $(if ($nBad) { ", preskoceno $nBad" } else { '' })) } catch { }
    } catch {
        $state.FluentErr = $_.Exception.Message
        try { Write-AuditLog "FLUENT STIL: $($state.FluentErr)" } catch { }
    }
}
# akcent Fluent-a = akcent Cer IT-a: cetke u boji akcenta Windowsa (SystemColors.AccentColor*) dobiju odgovarajucu nijansu akcenta Cer IT-a
function Set-CerFluentAccent($rd, [string]$hex) {
    $mix = [ordered]@{ AccentColor = @('#FFFFFF', 0.0); AccentColorLight1 = @('#FFFFFF', 0.22); AccentColorLight2 = @('#FFFFFF', 0.42); AccentColorLight3 = @('#FFFFFF', 0.62)
                       AccentColorDark1 = @('#000000', 0.18); AccentColorDark2 = @('#000000', 0.34); AccentColorDark3 = @('#000000', 0.5) }
    $map = @{}
    foreach ($nm in $mix.Keys) {
        try { $sc = [System.Windows.SystemColors]::$nm } catch { continue }
        if ($null -eq $sc) { continue }
        $c = [System.Windows.Media.ColorConverter]::ConvertFromString((Get-MixColor $hex $mix[$nm][0] $mix[$nm][1]))
        $map['{0:X2}{1:X2}{2:X2}' -f $sc.R, $sc.G, $sc.B] = $c
        $rd['System' + $nm] = $c                                                  # SystemAccentColor... (DynamicResource)
    }
    if ($map.Count -eq 0) { return }
    $fix = { param($col) $m = $map['{0:X2}{1:X2}{2:X2}' -f $col.R, $col.G, $col.B]; if ($null -eq $m) { return $null }; return [System.Windows.Media.Color]::FromArgb($col.A, $m.R, $m.G, $m.B) }
    foreach ($k0 in @($rd.Keys)) {
        $k = $k0.psobject.BaseObject
        $v = $rd[$k]
        try {
            if ($v -is [System.Windows.Media.SolidColorBrush]) {
                $nc = & $fix $v.Color
                if ($null -eq $nc) { continue }
                if ($v.IsFrozen) { $b = $v.Clone(); $b.Color = $nc; $rd[$k] = $b } else { $v.Color = $nc }
            } elseif ($v -is [System.Windows.Media.GradientBrush]) {
                $hit = $false; foreach ($gs in $v.GradientStops) { if ($null -ne (& $fix $gs.Color)) { $hit = $true } }
                if (-not $hit) { continue }
                $g = $(if ($v.IsFrozen) { $v.Clone() } else { $v })
                foreach ($gs in $g.GradientStops) { $nc = & $fix $gs.Color; if ($null -ne $nc) { $gs.Color = $nc } }
                if ($v.IsFrozen) { $rd[$k] = $g }
            }
        } catch { }
    }
}

# Cetke trenutne teme: osnova + boja (akcent)
function Get-ThemePalette {
    $b = $ThemeBases[$state.Theme]; if ($null -eq $b) { $b = $ThemeBases['Tamna'] }
    $a = $ThemeAccents[$state.Accent]; if ($null -eq $a) { $a = $ThemeAccents['Cerovo'] }
    $p = [ordered]@{}
    foreach ($k in $b.P.Keys) { $p[$k] = $b.P[$k] }
    $p['AccentBrush'] = $a.A; $p['AccentHoverBrush'] = $a.H; $p['AccentPressedBrush'] = $a.Pr; $p['OnAccentBrush'] = $a.On
    $p['AccentTextBrush'] = $(if ($b.Dark) { $a.TD } else { $a.TL })
    $p['CheckedRowBrush'] = $(if ($b.Dark) { $a.CD } else { $a.CL })
    $p['AccentSoftBrush'] = $(if ($b.Dark) { '#26' } else { '#1F' }) + $a.A.Substring(1)
    # 3.33.0: okvir polja za unos kad je mis iznad (umjesto popune) i cijena na akciji
    $p['InputHoverStrokeBrush'] = $(if ($b.P.Contains('InputHoverStrokeBrush')) { $b.P['InputHoverStrokeBrush'] } else { $b.P['ThumbHoverBrush'] })
    $p['SaleBrush'] = $(if ($b.P.Contains('SaleBrush')) { $b.P['SaleBrush'] } else { $b.P['ErrBrush'] })
    # 3.34.0 (macOS izgled): segmentirana kontrola, prekidac, izabrana stavka bocnog menija, prsten fokusa, semafor dugmad
    $p['SegTrackBrush'] = $(if ($b.P.Contains('SegTrackBrush')) { $b.P['SegTrackBrush'] } else { $b.P['ControlPressedBrush'] })
    $p['SegSelBrush'] = $(if ($b.P.Contains('SegSelBrush')) { $b.P['SegSelBrush'] } elseif ($b.Dark) { $b.P['ControlHoverBrush'] } else { $b.P['CardBrush'] })
    $p['SwitchOffBrush'] = $(if ($b.P.Contains('SwitchOffBrush')) { $b.P['SwitchOffBrush'] } else { $b.P['ControlStrokeBrush'] })
    $p['NavSelBrush'] = $(if ($b.P.Contains('NavSelBrush')) { $b.P['NavSelBrush'] } else { $b.P['RowSelectedBrush'] })
    # 3.69.0 (novi izgled): tekst izabrane stavke menija, zaglavlje tabele, glavno dugme (u ostalim temama = akcent, kao ranije)
    $p['NavSelTextBrush'] = $(if ($b.P.Contains('NavSelTextBrush')) { $b.P['NavSelTextBrush'] } else { $b.P['TextBrush'] })
    $p['GridHeaderBrush'] = $(if ($b.P.Contains('GridHeaderBrush')) { $b.P['GridHeaderBrush'] } else { $b.P['CardBrush'] })
    $p['PrimaryBrush'] = $(if ($b.P.Contains('PrimaryBrush')) { $b.P['PrimaryBrush'] } else { $a.A })
    $p['PrimaryHoverBrush'] = $(if ($b.P.Contains('PrimaryHoverBrush')) { $b.P['PrimaryHoverBrush'] } else { $a.H })
    $p['PrimaryPressedBrush'] = $(if ($b.P.Contains('PrimaryPressedBrush')) { $b.P['PrimaryPressedBrush'] } else { $a.Pr })
    $p['OnPrimaryBrush'] = $(if ($b.P.Contains('OnPrimaryBrush')) { $b.P['OnPrimaryBrush'] } else { $a.On })
    # strelica padajuceg spiska: u novom izgledu tiha (bez kvadrata u boji), u ostalim temama kao ranije (kvadrat u boji akcenta)
    $nl = ($state.Theme -like 'Moderna*')
    $p['ComboChevBrush'] = $(if ($nl) { '#00FFFFFF' } else { $a.A })
    $p['ComboChevTextBrush'] = $(if ($nl) { $b.P['MutedBrush'] } else { $a.On })
    # prsten fokusa: puna boja (pola akcenta, pola pozadine polja) - crta ga okvir polja, pa nema providnih spojeva
    $p['FocusRingBrush'] = Get-MixColor $b.P['ControlBrush'] $a.A $(if ($b.Dark) { 0.7 } else { 0.5 })
    $p['MacLightOffBrush'] = $(if ($b.Dark) { '#4A4A4D' } else { '#D5D5D8' })
    $p['MacLightOffStrokeBrush'] = $(if ($b.Dark) { '#3E3E41' } else { '#C4C4C8' })
    # obavjestenje (macOS): skoro neprovidna kartica i tanak obrub
    $p['WarnBrush'] = $(if ($b.P.Contains('WarnBrush')) { $b.P['WarnBrush'] } elseif ($b.Dark) { '#FFD60A' } else { '#A15C00' })
    $p['NotifBrush'] = $(if ($b.Dark) { '#F42C2C2E' } else { '#F8F6F6F7' })
    # polje pretrage u traci (3.36.1, kao na macOS-u: blaga ispuna bez jake ivice) i zatamnjenje prozora dok je pretraga aktivna
    $p['SearchFieldBrush'] = $(if ($b.Dark) { '#2BFFFFFF' } else { '#FFFFFF' })              # 3.36.2: izrazitije polje
    $p['SearchFieldStrokeBrush'] = $(if ($b.Dark) { '#29FFFFFF' } else { '#26000000' })
    $p['DimBrush'] = $(if ($b.Dark) { '#73000000' } else { '#38000000' })
    $p['NotifStrokeBrush'] = $(if ($b.Dark) { '#26FFFFFF' } else { '#1F000000' })
    $g = Get-GlassType
    if ($g -gt 0) {
        $al = $(if ($g -eq 3) { @{ Bg = '8C'; Bar = 'C4'; Side = 'B0' } } else { @{ Bg = '73'; Bar = 'B8'; Side = 'A0' } })
        $p['BgBrush'] = '#' + $al.Bg + $p['BgBrush'].Substring(1)
        $p['AppBarBrush'] = '#' + $al.Bar + $p['AppBarBrush'].Substring(1)
        $p['SidebarBrush'] = '#' + $al.Side + $p['SidebarBrush'].Substring(1)
    }
    return $p
}

# ---------- 4.2.0: zasebna boja vrha prozora (Podesavanja - Izgled - Vrh prozora) ----------
# config.ini [Izgled] VrhBoja = prazno (kao tema) / AKCENT / #RRGGBB, VrhNijansa = 10 - 100 (udio izabrane boje, ostatak je boja trake
# teme), VrhPrelaz = 1 (traka prelazi u drugu nijansu). Tekst, ikonice, dugmad i polje pretrage u traci dobijaju citljive boje (svijetle
# na tamnoj, tamne na svijetloj traci): cetke idu u resurse same trake (TitleBar), pa ostatak prozora ostaje u boji teme. Klasicna
# naslovna traka Windowsa (stil Windows) dobija istu boju.
$CerBarColors = [ordered]@{
    '#1F2328' = 'Tamna'; '#0F2747' = 'Ponoćna'; '#374151' = 'Grafit'; '#F7931D' = 'Narandžasta'; '#E0434F' = 'Crvena'; '#9F1239' = 'Bordo'
    '#DB2777' = 'Roze'; '#7C3AED' = 'Ljubičasta'; '#4F46E5' = 'Indigo'; '#2F80ED' = 'Plava'; '#0E7490' = 'Okean'; '#0F766E' = 'Tirkizna'
    '#15803D' = 'Zelena'; '#A16207' = 'Oker'; '#E9DCC4' = 'Pijesak'; '#FFFFFF' = 'Bijela'
}
$CerBarKeys = @('AppBarBrush', 'TextBrush', 'MutedBrush', 'DisabledBrush', 'ControlBrush', 'ControlHoverBrush', 'ControlPressedBrush', 'ControlStrokeBrush',
                'InputHoverStrokeBrush', 'CardStrokeBrush', 'SearchFieldBrush', 'SearchFieldStrokeBrush', 'AccentTextBrush')
# relativna osvijetljenost boje '#RRGGBB' (WCAG)
function Get-CerLum([string]$hex) {
    $c = @(1, 3, 5 | ForEach-Object { [Convert]::ToInt32($hex.Substring($_, 2), 16) / 255.0 })
    $c = @($c | ForEach-Object { if ($_ -le 0.03928) { $_ / 12.92 } else { [Math]::Pow(($_ + 0.055) / 1.055, 2.4) } })
    return (0.2126 * $c[0] + 0.7152 * $c[1] + 0.0722 * $c[2])
}
function ConvertTo-CerBgr([string]$hex) { return [Convert]::ToInt32($hex.Substring(5, 2) + $hex.Substring(3, 2) + $hex.Substring(1, 2), 16) }
# boje vrha prozora ($null = kao tema): Bg / Bg2 (prelaz), Dark (svijetli tekst), cetke za sadrzaj trake
function Get-CerBarLook {
    $v = [string]$state.BarColor
    if (-not $v) { return $null }
    $b = $ThemeBases[$state.Theme]; if ($null -eq $b) { $b = $ThemeBases['Tamna'] }
    $a = $ThemeAccents[$state.Accent]; if ($null -eq $a) { $a = $ThemeAccents['Cerovo'] }
    $t = $(if ($v -eq 'AKCENT') { $a.A } elseif ($v -match '^#[0-9A-Fa-f]{6}$') { $v.ToUpperInvariant() } else { '' })
    if (-not $t) { return $null }
    $sh = 100; try { $sh = [int]$state.BarShade } catch { $sh = 100 }
    $sh = [Math]::Max(10, [Math]::Min(100, $sh))
    $bg = Get-MixColor $b.P.AppBarBrush $t ($sh / 100.0)
    $bg2 = $bg
    if ($state.BarGrad) { $bg2 = $(if ($v -eq 'AKCENT') { Get-MixColor $bg $a.L2 0.6 } else { Get-MixColor $bg $a.A 0.4 }) }
    $l1 = Get-CerLum $bg; $l2 = Get-CerLum $bg2
    $cw = [Math]::Min(1.05 / ($l1 + 0.05), 1.05 / ($l2 + 0.05)); $cb = [Math]::Min(($l1 + 0.05) / 0.05, ($l2 + 0.05) / 0.05)
    $dark = ($cw -ge $cb)                                                # bijeli tekst je citljiviji od crnog (na oba kraja prelaza)
    $txt = $(if ($dark) { '#F7F8FA' } else { '#15171A' })
    $br = [ordered]@{
        TextBrush = $txt
        MutedBrush = $(if ($dark) { '#CCFFFFFF' } else { '#A6000000' })
        DisabledBrush = $(if ($dark) { '#80FFFFFF' } else { '#66000000' })
        ControlBrush = $(if ($dark) { '#1FFFFFFF' } else { '#B3FFFFFF' })
        ControlHoverBrush = $(if ($dark) { '#2EFFFFFF' } else { '#14000000' })
        ControlPressedBrush = $(if ($dark) { '#40FFFFFF' } else { '#24000000' })
        ControlStrokeBrush = $(if ($dark) { '#40FFFFFF' } else { '#2E000000' })
        InputHoverStrokeBrush = $(if ($dark) { '#73FFFFFF' } else { '#4D000000' })
        CardStrokeBrush = (Get-MixColor $bg '#000000' $(if ($dark) { 0.35 } else { 0.12 }))
        SearchFieldBrush = $(if ($dark) { '#29FFFFFF' } else { '#F2FFFFFF' })
        SearchFieldStrokeBrush = $(if ($dark) { '#3DFFFFFF' } else { '#29000000' })
        AccentTextBrush = $txt
    }
    return @{ Bg = $bg; Bg2 = $bg2; Dark = $dark; Text = $txt; Brushes = $br }
}
# cetke vrha prozora u resurse trake (TitleBar) prozora; bez posebne boje - kljucevi se uklone (traka u boji teme)
function Set-CerBarRes($win) {
    $bar = $null; try { $bar = $win.FindName('TitleBar') } catch { $bar = $null }
    if ($bar -isnot [System.Windows.FrameworkElement]) { return }
    $lk = Get-CerBarLook
    if ($null -eq $lk) { foreach ($k in $CerBarKeys) { if ($bar.Resources.Contains($k)) { $bar.Resources.Remove($k) } }; Update-CerSideBrandOf $win; return }
    $al = ''; $g = Get-GlassType; if ($g -gt 0) { $al = $(if ($g -eq 3) { 'C4' } else { 'B8' }) }      # staklo: traka poluprovidna kao u temi
    $c1 = [System.Windows.Media.ColorConverter]::ConvertFromString('#' + $al + $lk.Bg.Substring(1))
    if ($lk.Bg2 -ne $lk.Bg) {
        $c2 = [System.Windows.Media.ColorConverter]::ConvertFromString('#' + $al + $lk.Bg2.Substring(1))
        $bb = [System.Windows.Media.LinearGradientBrush]::new($c1, $c2, 0.0)
    } else { $bb = [System.Windows.Media.SolidColorBrush]::new($c1) }
    $bb.Freeze(); $bar.Resources['AppBarBrush'] = $bb.psobject.BaseObject
    foreach ($k in $lk.Brushes.Keys) {
        $x = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.ColorConverter]::ConvertFromString($lk.Brushes[$k])); $x.Freeze()
        $bar.Resources[$k] = $x.psobject.BaseObject
    }
    Update-CerSideBrandOf $win
}
function Update-CerSideBrandOf($win) {
    try { if ($null -ne $state.Side) { $x = $state.Side[(Get-CerId $win)]; if ($null -ne $x) { Update-CerSideBrand $x } } } catch { }
}
# 4.3.0: zaglavlje bocnog menija (logo Cer IT) u boji vrha prozora - Podesavanja - Izgled - Vrh prozora ([Izgled] VrhMeni = 1 / 0,
# prazno = 1). Iste cetke kao traka prozora; visina = visina trake (ivica ispod je u istoj liniji), logo je na sredini visine.
function Update-CerSideBrand($sb) {
    if ($null -eq $sb -or $null -eq $sb.BrandBd) { return }
    $bd = $sb.BrandBd
    $bar = $null; try { $bar = $sb.Win.FindName('TitleBar') } catch { $bar = $null }
    $on = ([bool]$state.BarRail -and $null -ne $bar -and $bar.Resources.Contains('AppBarBrush'))
    foreach ($k in $CerBarKeys) { if ($bd.Resources.Contains($k)) { $bd.Resources.Remove($k) } }
    if (-not $on) {
        $bd.Background = [System.Windows.Media.Brushes]::Transparent; $bd.BorderThickness = [System.Windows.Thickness]::new(0)
        $bd.ClearValue([System.Windows.FrameworkElement]::HeightProperty); $bd.Margin = [System.Windows.Thickness]::new(0)
        if ($null -ne $sb.Brand) { $sb.Brand.Margin = $(if ($state.SideCol) { [System.Windows.Thickness]::new(11, 16, 0, 14) } else { [System.Windows.Thickness]::new(18, 16, 14, 14) }) }      # 4.8.2: skupljen meni - samo znak
        return
    }
    foreach ($k in $CerBarKeys) { if ($bar.Resources.Contains($k)) { $bd.Resources[$k] = $bar.Resources[$k] } }
    $bd.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'AppBarBrush')
    $bd.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
    $bd.BorderThickness = [System.Windows.Thickness]::new(0, 0, 0, 1)
    $h = $bar.ActualHeight; if ($h -le 0) { $h = 52 }
    $bd.Height = $h
    $bd.Margin = [System.Windows.Thickness]::new(0, 0, 0, 12)
    if ($null -ne $sb.Brand) { $sb.Brand.Margin = $(if ($state.SideCol) { [System.Windows.Thickness]::new(11, 0, 0, 0) } else { [System.Windows.Thickness]::new(18, 0, 14, 0) }) }
    if (-not $sb.BrandHooked) {
        $sb.BrandHooked = $true
        $bar.Add_SizeChanged({ param($s, $e) $w = [System.Windows.Window]::GetWindow($s); if ($null -eq $w) { return }; $x = $state.Side[(Get-CerId $w)]; if ($null -ne $x) { try { Update-CerSideBrand $x } catch { } } })
    }
}
# Popup u traci (rezultati pretrage) ima boje prozora, a ne trake: pri otvaranju dobije cetke prozora
function Sync-CerPopupRes($pop) {
    if ($null -eq $pop -or $pop.Child -isnot [System.Windows.FrameworkElement]) { return }
    $w = $null; try { $w = [System.Windows.Window]::GetWindow($pop.PlacementTarget) } catch { $w = $null }
    $res = $pop.Child.Resources
    foreach ($k in $CerBarKeys) {
        if ($null -ne $w -and $w.Resources.Contains($k)) { $res[$k] = $w.Resources[$k] } elseif ($res.Contains($k)) { $res.Remove($k) }
    }
}

# Pravi broj builda Windowsa. [Environment]::OSVersion moze "lagati": programu bez Windows 10/11 oznake u manifestu
# (npr. skripta kompajlirana u .exe) Windows javlja 6.2.9200 (Windows 8). Registar daje pravu vrijednost.
function Get-WinBuild {
    $b = 0
    try { $b = [int]((Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -Name 'CurrentBuildNumber' -ErrorAction Stop).CurrentBuildNumber) } catch { $b = 0 }
    if ($b -le 0) { try { $b = [int]((Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -Name 'CurrentBuild' -ErrorAction Stop).CurrentBuild) } catch { $b = 0 } }
    if ($b -le 0) { $b = [Environment]::OSVersion.Version.Build }
    return $b
}
$WinBuild = Get-WinBuild
# Efekat stakla: 0 = iskljucen, 2 = Mica, 3 = Akril. Windows 11 (build 22000+); Akril od 22621 (inace Mica).
function Get-GlassType {
    $b = $WinBuild
    if ($b -lt 22000) { return 0 }
    if ($state.WinStyle -eq 'macOS') { return 0 }          # staklo samo uz naslovnu traku Windowsa (vidi Add-MacChrome)
    switch ($state.Glass) { 'Mica' { return 2 } 'Akril' { if ($b -ge 22621) { return 3 } else { return 2 } } default { return 0 } }
}
function Test-GlassSupported { return ($WinBuild -ge 22000) }
function Set-WindowCaption($win) {
    try {
        $h = (New-Object System.Windows.Interop.WindowInteropHelper($win)).Handle
        if ($h -eq [IntPtr]::Zero) { return }          # prozor jos nije prikazan - boji ga Add-Chrome
        $c = $ThemeBases[$state.Theme]; if ($null -eq $c) { $c = $ThemeBases['Tamna'] }
        $dark = $(if ($c.Dark) { 1 } else { 0 })
        $src = [System.Windows.Interop.HwndSource]::FromHwnd($h)
        # 3.71.0: stranica jednog prozora (child prozora Pocetne) - bez stakla i naslovne trake, puna pozadina (providna bi bila crna)
        $child = $false; try { $child = ($null -ne $state.CerChild -and $state.CerChild.ContainsKey((Get-CerId $win))) } catch { }
        if ($child) {
            if ($state.GlassOn.ContainsKey([int64]$h)) { [void][WinChrome]::Backdrop($h, $dark, 0); $state.GlassOn.Remove([int64]$h) }
            if ($src) { $src.CompositionTarget.BackgroundColor = [System.Windows.Media.ColorConverter]::ConvertFromString($c.P.BgBrush) }
            return
        }
        $g = Get-GlassType
        if ($g -gt 0) {
            # staklo: WPF crta poluprozirno preko efekta koji crta Windows (pozadina prozora = BgBrush sa providnoscu)
            if ($src) { $src.CompositionTarget.BackgroundColor = [System.Windows.Media.Colors]::Transparent }
            if ([WinChrome]::Backdrop($h, $dark, $g)) { $state.GlassOn[[int64]$h] = $true; return }
            $state.GlassFailed = $true
        }
        if ($state.GlassOn.ContainsKey([int64]$h)) { [void][WinChrome]::Backdrop($h, $dark, 0); $state.GlassOn.Remove([int64]$h) }
        if ($src) { $src.CompositionTarget.BackgroundColor = [System.Windows.Media.ColorConverter]::ConvertFromString($c.P.BgBrush) }
        $lk = $null; try { $lk = Get-CerBarLook } catch { $lk = $null }
        if ($null -ne $lk) { [WinChrome]::Apply($h, $(if ($lk.Dark) { 1 } else { 0 }), (ConvertTo-CerBgr $lk.Bg), (ConvertTo-CerBgr $lk.Text)); return }      # 4.2.0
        [WinChrome]::Apply($h, $dark, $c.Caption, $c.Text)
    } catch { }
}

# Cetke, font i velicina prikaza trenutne teme u prozor (+ naslovna traka)
function Set-WindowTheme($win) {
    if ($state.FluentWant -or $null -ne $state.FluentRd) { Update-CerFluent }      # 4.0.0: Fluent stil prati temu i akcent
    $pal = Get-ThemePalette
    foreach ($k in $pal.Keys) {
        # [tip]::new, a ne New-Object: New-Object vraca PowerShell omotac (PSObject), pa bi WPF u resursima dobio
        # tekst "#FF262527" umjesto cetke (greska "... is not a valid value for property 'Background'").
        $b = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.ColorConverter]::ConvertFromString($pal[$k]))
        $b.Freeze()
        $win.Resources[$k] = $b.psobject.BaseObject
    }
    try { Set-CerBarRes $win } catch { }                                    # 4.2.0: zasebna boja vrha prozora
    # linija ispod trake aplikacije prati boju teme
    $a = $ThemeAccents[$state.Accent]; if ($null -eq $a) { $a = $ThemeAccents['Cerovo'] }
    $lg = [System.Windows.Media.LinearGradientBrush]::new()
    $lg.StartPoint = [System.Windows.Point]::new(0, 0); $lg.EndPoint = [System.Windows.Point]::new(1, 0)
    foreach ($gs in @(@($a.A, 0.0), @($a.L2, 0.55), @(('#00' + $a.L2.Substring(1)), 1.0))) {
        $lg.GradientStops.Add([System.Windows.Media.GradientStop]::new([System.Windows.Media.ColorConverter]::ConvertFromString($gs[0]), $gs[1]))
    }
    $lg.Freeze()
    $mac = ($state.WinStyle -eq 'macOS')
    # macOS i novi izgled Cer IT (3.69.0): bez linije u boji ispod trake (traka se od sadrzaja odvaja samo tankom linijom)
    $win.Resources['BrandLineBrush'] = $(if ($mac -or $state.Theme -like 'Moderna*') { [System.Windows.Media.Brushes]::Transparent } else { $lg.psobject.BaseObject })
    # 3.74.0: padajuci spiskovi i meniji se pojave pretapanjem (kao u Windows 11) kad su animacije ukljucene
    $win.Resources['CerPopupAnim'] = $(if (Test-CerAnimOn) { [System.Windows.Controls.Primitives.PopupAnimation]::Fade } else { [System.Windows.Controls.Primitives.PopupAnimation]::None })
    # 3.72.0: oznake u tabelama - bedz (obojena kapsula) ili tacka u boji
    $pill = ($state.BadgeMode -ne 'TACKA')
    $win.Resources['BadgeFillOpacity'] = [double]$(if ($pill) { 0.16 } else { 0.0 })
    $win.Resources['BadgePad'] = $(if ($pill) { [System.Windows.Thickness]::new(7, 2, 9, 2) } else { [System.Windows.Thickness]::new(0) })
    # elementi koji se vide samo uz Windows stil (logotip i razdjelnik u trakama modula)
    $win.Resources['WinOnlyVisibility'] = $(if ($mac) { [System.Windows.Visibility]::Collapsed } else { [System.Windows.Visibility]::Visible })
    # logotip: prilagodjena slika (BrandImage) ili vektorski znak Cer IT (BrandMarkVisibility)
    $win.Resources['BrandImage'] = $(if ($state.LogoImage) { $state.LogoImage } else { $null })
    $win.Resources['BrandMarkVisibility'] = $(if ($state.LogoImage) { [System.Windows.Visibility]::Collapsed } else { [System.Windows.Visibility]::Visible })
    # font i velicina prikaza (cijeli sadrzaj prozora se uvecava / umanjuje)
    try {
        $ff = Get-AppFontFamily $state.FontName
        $win.FontFamily = $ff
        $win.Resources['AppFont'] = $ff.psobject.BaseObject       # oblacici (ToolTip) nisu u stablu prozora - font im daje stil
    } catch { }
    if ($win.Content -is [System.Windows.FrameworkElement]) {
        $z = [double]$state.Zoom / 100
        $win.Content.LayoutTransform = $(if ([Math]::Abs($z - 1) -lt 0.001) { $null } else { [System.Windows.Media.ScaleTransform]::new($z, $z) })
    }
    Set-WindowCaption $win
}

# Sunce u tamnoj temi (prelazak na svijetlu), mjesec u svijetloj
function Update-ThemeButtons {
    $dark = Test-ThemeDark
    foreach ($b in @($mBtnTheme, $lnBtnTheme, $sBtnTheme, $wBtnTheme, $oBtnTheme, $kBtnTheme, $pBtnTheme, $fBtnTheme, $prBtnTheme, $ktBtnTheme)) {
        if ($null -eq $b) { continue }
        $b.Content = if ($dark) { [string][char]0xE706 } else { [string][char]0xE708 }
        $b.ToolTip = if ($dark) { 'Svijetla tema' } else { 'Tamna tema' }
    }
}

# Primjena izgleda u svim prozorima odjednom i upis u config.ini -> [Izgled]
function Set-AppLook([string]$base, [string]$accent, [string]$font, [int]$zoom) {
    if ($base -and $ThemeBases.Contains($base)) { $state.Theme = $base }
    if ($accent -and $ThemeAccents.Contains($accent)) { $state.Accent = $accent }
    if ($font) { $state.FontName = $font }
    if ($zoom -ge 80 -and $zoom -le 150) { $state.Zoom = $zoom }
    foreach ($w in @($mainWin, $lnWin, $sWin, $wWin, $oWin, $kWin, $pWin, $fWin, $prWin, $ktWin, $ntWin)) { if ($null -ne $w) { Set-WindowTheme $w } }
    Update-ThemeButtons
    $kv = [ordered]@{ 'Izgled/Tema' = $state.Theme; 'Izgled/Akcent' = $state.Accent; 'Izgled/Font' = $state.FontName; 'Izgled/Velicina' = [string]$state.Zoom }
    $chg = [ordered]@{}
    foreach ($k in $kv.Keys) { if ([string]$state.IniSaved[$k] -cne [string]$kv[$k]) { $chg[$k] = $kv[$k] } }
    if ($chg.Count -gt 0 -and (Update-IniFile $IniFile $chg)) { foreach ($k in $chg.Keys) { $state.IniSaved[$k] = [string]$chg[$k] } }
}
function Set-AppTheme([string]$name) { Set-AppLook $name '' '' 0 }
# 4.2.0: vrh prozora - boja ('' = kao tema, AKCENT, #RRGGBB), nijansa (10 - 100) i prelaz; $null = bez promjene. Svi prozori + config.ini
function Set-AppBar($color = $null, $shade = $null, $grad = $null, $rail = $null) {
    if ($null -ne $rail) { $state.BarRail = [bool]$rail }
    if ($null -ne $color) { $c = ([string]$color).Trim().ToUpperInvariant(); if ($c -ne 'AKCENT' -and $c -notmatch '^#[0-9A-F]{6}$') { $c = '' }; $state.BarColor = $c }
    if ($null -ne $shade) { $state.BarShade = [Math]::Max(10, [Math]::Min(100, [int]$shade)) }
    if ($null -ne $grad) { $state.BarGrad = [bool]$grad }
    foreach ($w in @($mainWin, $lnWin, $sWin, $wWin, $oWin, $kWin, $pWin, $fWin, $prWin, $ktWin, $ntWin)) { if ($null -ne $w) { Set-WindowTheme $w } }
    $kv = [ordered]@{ 'Izgled/VrhBoja' = [string]$state.BarColor; 'Izgled/VrhNijansa' = $(if ([int]$state.BarShade -eq 100) { '' } else { [string]$state.BarShade })
                      'Izgled/VrhPrelaz' = $(if ($state.BarGrad) { '1' } else { '' }); 'Izgled/VrhMeni' = $(if ($state.BarRail) { '' } else { '0' }) }
    $chg = [ordered]@{}
    foreach ($k in $kv.Keys) { if ([string]$state.IniSaved[$k] -cne [string]$kv[$k]) { $chg[$k] = $kv[$k] } }
    if ($chg.Count -gt 0 -and (Update-IniFile $IniFile $chg)) { foreach ($k in $chg.Keys) { $state.IniSaved[$k] = [string]$chg[$k] } }
}

# Stil prozora (3.34.0): macOS (semafor dugmad, bez naslovne trake Windowsa) ili Windows. Upisuje se u config.ini
# [Izgled] Stil i primjenjuje pri sljedecem pokretanju (okvir postojecih prozora se ne mijenja u hodu).
function Set-AppStyle([string]$style) {
    if (@('macOS', 'Windows') -notcontains $style) { return }
    if ([string]$state.IniSaved['Izgled/Stil'] -cne $style -and (Update-IniFile $IniFile ([ordered]@{ 'Izgled/Stil' = $style }))) { $state.IniSaved['Izgled/Stil'] = $style }
}

# Efekat stakla na svim prozorima ('' / Mica / Akril) + config.ini [Izgled] Staklo
function Set-AppGlass([string]$mode) {
    if (@('', 'Mica', 'Akril') -notcontains $mode) { $mode = '' }
    $state.Glass = $mode
    $state.GlassFailed = $false
    foreach ($w in @($mainWin, $lnWin, $sWin, $wWin, $oWin, $kWin, $pWin, $fWin, $prWin, $ktWin, $ntWin)) { if ($null -ne $w) { Set-WindowTheme $w } }
    if ([string]$state.IniSaved['Izgled/Staklo'] -cne $mode -and (Update-IniFile $IniFile ([ordered]@{ 'Izgled/Staklo' = $mode }))) { $state.IniSaved['Izgled/Staklo'] = $mode }
}
# Ikonica aplikacije: putanja .ico ili '' (logotip / znak) - ikone svih prozora + config.ini [Izgled] Ikona
function Set-AppIconFile([string]$path) {
    $img = $null
    if ($path) { $img = Read-AppIconFile $path; if ($null -eq $img) { return $false } }
    $state.IconPath = $path
    $state.IconImage = $img
    $ic = Get-AppIcon; if ($ic) { $script:appIcon = $ic }
    foreach ($w in @($mainWin, $lnWin, $sWin, $wWin, $oWin, $kWin, $pWin, $fWin, $prWin, $ktWin, $ntWin)) { if ($null -ne $w -and $ic) { try { $w.Icon = $ic } catch { } } }
    if ([string]$state.IniSaved['Izgled/Ikona'] -cne $path -and (Update-IniFile $IniFile ([ordered]@{ 'Izgled/Ikona' = $path }))) { $state.IniSaved['Izgled/Ikona'] = $path }
    return $true
}
# Logotip aplikacije: putanja slike ili '' (znak Cer IT) - trake svih prozora, ikone prozora + config.ini [Izgled] Logo
function Set-AppLogo([string]$path) {
    $img = $null
    if ($path) { $img = Read-AppLogo $path; if ($null -eq $img) { return $false } }
    $state.LogoPath = $path
    $state.LogoImage = $img
    $ic = Get-AppIcon; if ($ic) { $script:appIcon = $ic }
    foreach ($w in @($mainWin, $lnWin, $sWin, $wWin, $oWin, $kWin, $pWin, $fWin, $prWin, $ktWin, $ntWin)) {
        if ($null -eq $w) { continue }
        Set-WindowTheme $w
        if ($ic) { try { $w.Icon = $ic } catch { } }
    }
    if ([string]$state.IniSaved['Izgled/Logo'] -cne $path -and (Update-IniFile $IniFile ([ordered]@{ 'Izgled/Logo' = $path }))) { $state.IniSaved['Izgled/Logo'] = $path }
    return $true
}

# Dugme sunce / mjesec: tamna <-> svijetla osnova (sve tamne -> Svijetla, sve svijetle -> Tamna; macOS teme -> par macOS)
function Switch-AppTheme {
    $mac = ($state.Theme -like 'Mac*')
    if ($state.Theme -like 'Moderna*') { Set-AppTheme $(if (Test-ThemeDark) { 'Moderna' } else { 'ModernaTamna' }); return }     # 3.69.0
    $pair = @{ SolarTamna = 'SolarSvijetla'; SolarSvijetla = 'SolarTamna'; Moka = 'Latte'; Latte = 'Moka' }                        # 4.2.0: parovi
    if ($pair.ContainsKey([string]$state.Theme)) { Set-AppTheme $pair[[string]$state.Theme]; return }
    if (Test-ThemeDark) { Set-AppTheme $(if ($mac) { 'MacSvijetla' } else { 'Svijetla' }) }
    else { Set-AppTheme $(if ($mac) { 'MacTamna' } else { 'Tamna' }) }
}

# ---------- velicina prozora modula (Podesavanja - Izgled; config.ini [Izgled] Prozori) ----------
# Kompaktno = manji prozor; Standardno = velicina iz dizajna prozora; Veliko = ~94% radne povrsine ekrana;
# Maksimalno = preko cijelog ekrana. Uvijek u granicama ekrana (i Standardno na malom ekranu).
# Primjenjuje se pri otvaranju modula; rucno promijenjena velicina ostaje dok se izbor ne promijeni.
$WinSizeModes = [ordered]@{ Kompaktno = 'Kompaktno'; Standardno = 'Standardno'; Veliko = 'Veliko'; Maksimalno = 'Preko cijelog ekrana' }
function Get-WinSizeMode {
    if (-not $state.WinMode) { $m = [string]$state.IniSaved['Izgled/Prozori']; $state.WinMode = $(if ($WinSizeModes.Contains($m)) { $m } else { 'Standardno' }) }
    return $state.WinMode
}
function Set-WinSizeMode([string]$m) {
    if (-not $WinSizeModes.Contains($m)) { $m = 'Standardno' }
    $state.WinMode = $m
    if ([string]$state.IniSaved['Izgled/Prozori'] -cne $m -and (Update-IniFile $IniFile ([ordered]@{ 'Izgled/Prozori' = $m }))) { $state.IniSaved['Izgled/Prozori'] = $m }
}
function Get-WinSizeFor($design, [string]$mode, $wa, [double]$minW, [double]$minH) {        # -> @(sirina, visina); bez prozora (provjerljivo)
    $w = [double]$design[0]; $h = [double]$design[1]
    if ([double]::IsNaN($w) -or $w -le 0) { $w = 1200 }
    if ([double]::IsNaN($h) -or $h -le 0) { $h = 800 }
    switch ($mode) {
        'Kompaktno' { $w = [Math]::Min($w * 0.8, $wa.Width * 0.72); $h = [Math]::Min($h * 0.8, $wa.Height * 0.8) }
        'Veliko'    { $w = [Math]::Max($w, $wa.Width * 0.94); $h = [Math]::Max($h, $wa.Height * 0.94) }     # nikad manje od Standardno
    }
    $w = [Math]::Min([Math]::Max($w, [Math]::Min($minW, $wa.Width)), $wa.Width)
    $h = [Math]::Min([Math]::Max($h, [Math]::Min($minH, $wa.Height)), $wa.Height)
    return @([Math]::Round($w), [Math]::Round($h))
}
function Set-ToolWindowSize($win) {
    $mode = Get-WinSizeMode
    if ($null -eq $state.WinSized) { $state.WinSized = @{} }
    $id = [System.Runtime.CompilerServices.RuntimeHelpers]::GetHashCode($win)
    $rec = $state.WinSized[$id]
    if ($null -eq $rec) {                                                   # dizajn iz XAML-a (prvi put); 3.70.0: jedan prozor - dizajn Pocetne
        $rec = $(if ($null -ne $state.CerDesign) { @{ W = $state.CerDesign[0]; H = $state.CerDesign[1]; Mode = '' } } else { @{ W = $win.Width; H = $win.Height; Mode = '' } })
        $state.WinSized[$id] = $rec
    }
    if ($rec.Mode -eq $mode) { return }
    $rec.Mode = $mode
    if ($mode -eq 'Maksimalno') { $win.WindowState = [System.Windows.WindowState]::Maximized; return }
    if ($win.WindowState -eq [System.Windows.WindowState]::Maximized) { $win.WindowState = [System.Windows.WindowState]::Normal }
    $wa = [System.Windows.SystemParameters]::WorkArea
    $minW = $(if ([double]::IsNaN($win.MinWidth)) { 0 } else { $win.MinWidth }); $minH = $(if ([double]::IsNaN($win.MinHeight)) { 0 } else { $win.MinHeight })
    $sz = Get-WinSizeFor @($rec.W, $rec.H) $mode $wa $minW $minH
    $win.Width = $sz[0]; $win.Height = $sz[1]
    $win.Left = $wa.Left + ($wa.Width - $sz[0]) / 2; $win.Top = $wa.Top + ($wa.Height - $sz[1]) / 2
}

# Prozor modula (plocica / Open-CerModule). 3.70.0: jedan prozor - modul se prikaze na mjestu i u velicini trenutne
# stranice, a trenutna se zatvori / sakrije (Show-CerMain, Navigacija). Ako je vec otvoren, samo se vrati u prvi plan.
function Show-ToolWindow($win) { [void](Show-CerMain $win) }

# Pojavljivanje sadrzaja prozora / stranice. 3.34.0 (macOS, minimum animacija): prozori i stranice se prikazuju odmah,
# bez prelaza (ranije: providnost 0 -> 1 i pomak 8 px). Funkcija ostaje zbog poziva iz modula.
function Invoke-FadeIn($el, [int]$ms = 0) { Invoke-CerTransition $el -Inner }      # 3.74.0: stranica unutar modula (Operacije, Kompanija, Sesije)

# Povratak na Pocetnu (-Launcher: stavka Pocetna u bocnom meniju) ili poziv iz zatvaranja prozora modula (bez -Launcher):
# 3.70.0 (jedan prozor) - prelazak na drugu stranicu zatvara modul (Show-CerMain postavi CerNavClosing) i tada se ovdje ne
# radi nista; inace je to X / Alt+F4 na stranici modula = izlaz iz aplikacije, kao X na Launcheru.
function Show-Home([switch]$Launcher) {
    if ($state.AppClosing -or -not $state.LoggedIn) { return }
    if ($Launcher) { [void](Show-CerMain $lnWin); return }
    if ($state.CerNavClosing) { return }
    Exit-App
}
