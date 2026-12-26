# 공통 부품. 버튼 · 입력 칸 · 카드 · 메뉴 항목 같은 모양은 여기서만 정한다.
# 기능(애드온) 모듈은 아래 New-Wt* 함수와 스타일 이름만 쓰고, 색 값이나 글꼴 이름을 직접 쓰지 않는다.
# 색 · 크기는 Theme.psm1의 리소스(B.* · F.* · Font.*)를 DynamicResource로 참조해서, 테마를 바꾸면 바로 반영된다.

$ErrorActionPreference = 'Stop'

$script:ns = 'xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"'
$script:tableHeads = [Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()

# 스타일 모음. 색은 Style.Triggers에서 바꾼다 (템플릿 트리거로 바꾸면 BasedOn 스타일에서 덮어쓸 수 없어서).
$script:styleParts = @{
    Base = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">

  <!-- 창 짜임 전용 치수: 디자인 2판 6·8절. Theme의 공통 토큰과 분리한다. -->
  <sys:Double x:Key="F.Chrome.Height">32</sys:Double>
  <sys:Double x:Key="F.Nav.Width">48</sys:Double>
  <sys:Double x:Key="F.SidePanel.RailWidth">28</sys:Double>
  <sys:Double x:Key="F.SidePanel.Gap">8</sys:Double>
  <sys:Double x:Key="F.SidePanel.Breakpoint">1200</sys:Double>
  <Style x:Key="Shell.Window" TargetType="Window">
    <Setter Property="Width" Value="1280"/><Setter Property="Height" Value="800"/>
    <Setter Property="MinWidth" Value="1024"/><Setter Property="MinHeight" Value="640"/>
  </Style>
  <Style x:Key="Shell.Brand" TargetType="Border">
    <Setter Property="Width" Value="16"/><Setter Property="Height" Value="16"/>
    <Setter Property="CornerRadius" Value="4"/><Setter Property="Margin" Value="12,0,0,0"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="Background" Value="{DynamicResource B.Accent}"/>
  </Style>
  <Style x:Key="Shell.BrandLetter" TargetType="TextBlock">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="10"/><Setter Property="FontWeight" Value="Bold"/>
    <Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/>
    <Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/>
  </Style>

  <!-- 키보드 포커스: 바깥 2 + 안쪽 1, 요소에서 1 띄움. 행은 안쪽에 그린다. -->
  <Style x:Key="Focus.Outside" TargetType="Control">
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Control">
      <Grid Margin="-4" IsHitTestVisible="False">
        <Border BorderBrush="{DynamicResource B.Text.Primary}" BorderThickness="2" CornerRadius="4"/>
        <Border Margin="2" BorderBrush="{DynamicResource B.Bg.Surface}" BorderThickness="1" CornerRadius="2"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Focus.Inside" TargetType="Control">
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Control">
      <Grid Margin="1" IsHitTestVisible="False">
        <Border BorderBrush="{DynamicResource B.Text.Primary}" BorderThickness="2"/>
        <Border Margin="2" BorderBrush="{DynamicResource B.Bg.Surface}" BorderThickness="1"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 글자가 왼쪽 끝에서 바로 시작하는 단추: 왼쪽으로 6 내밀어 첫 글자를 가리지 않는다 -->
  <Style x:Key="Focus.Text" TargetType="Control">
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Control">
      <Grid Margin="-6,1,1,1" IsHitTestVisible="False">
        <Border BorderBrush="{DynamicResource B.Text.Primary}" BorderThickness="2"/>
        <Border Margin="2" BorderBrush="{DynamicResource B.Bg.Surface}" BorderThickness="1"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
  </Style>

  <Style x:Key="T.Body" TargetType="TextBlock">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Body.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Body.LineHeight}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="TextWrapping" Value="Wrap"/>
  </Style>
  <Style x:Key="T.Sub" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Caption.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Caption.LineHeight}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
  </Style>
  <Style x:Key="T.Title" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="FontSize" Value="{DynamicResource F.Title}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Title.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Title.LineHeight}"/>
  </Style>
  <Style x:Key="T.Display" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="FontSize" Value="{DynamicResource F.Display}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Display.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Display.LineHeight}"/>
  </Style>
  <Style x:Key="T.H2" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="FontSize" Value="{DynamicResource F.BodyStrong}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.BodyStrong.LineHeight}"/>
  </Style>
  <Style x:Key="T.Dialog" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="FontSize" Value="{DynamicResource F.Subtitle}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Subtitle.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Subtitle.LineHeight}"/>
  </Style>
  <Style x:Key="T.Strong" TargetType="TextBlock" BasedOn="{StaticResource T.H2}"/>
  <Style x:Key="T.Icon" TargetType="TextBlock">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Icon}"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="HorizontalAlignment" Value="Center"/>
  </Style>

  <Style x:Key="Card" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Card}"/>
    <Setter Property="Padding" Value="{DynamicResource F.Padding.Card}"/>
  </Style>
  <Style x:Key="Panel.Surface" TargetType="Border" BasedOn="{StaticResource Card}"><Setter Property="Padding" Value="0"/></Style>
  <!-- 첫 실행 업무시간: 창 바탕 가운데의 카드 한 장(폭 600까지, 창이 낮으면 화면이 스크롤된다) -->
  <Style x:Key="Setup.Card" TargetType="Border" BasedOn="{StaticResource Card}">
    <Setter Property="MaxWidth" Value="600"/><Setter Property="Margin" Value="24"/><Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Divider" TargetType="Border">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Divider}"/>
    <Setter Property="BorderThickness" Value="0,1,0,0"/>
  </Style>

  <Style x:Key="Btn" TargetType="Button">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Body.Weight}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Btn.Primary" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Background" Value="{DynamicResource B.Accent}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent.Hover}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent.Pressed}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <!-- 투명 단추도 Btn의 올림·누름·비활성 글자·포커스 처리를 공유한다. -->
  <Style x:Key="Btn.Flat" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderBrush" Value="Transparent"/>
    <Style.Triggers>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="Transparent"/>
        <Setter Property="BorderBrush" Value="Transparent"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Btn.Danger" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/>
  </Style>
  <Style x:Key="Btn.Link" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/>
  </Style>
  <Style x:Key="Btn.Icon" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Width" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="MinHeight" Value="0"/>
    <Setter Property="Padding" Value="0"/>
  </Style>
  <Style x:Key="Sidebar.Collapse" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 업무 오른쪽 설명: 공용 보조 칸(Shell.SidePanel) 안의 내용. 안쪽 좌우 16 -->
  <Style x:Key="Workflows.HelpBody" TargetType="StackPanel"><Setter Property="Margin" Value="16,0,16,12"/></Style>
  <Style x:Key="Btn.Chrome" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="46"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Control}"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Btn.Canvas" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Btn.TitleAction" TargetType="Button" BasedOn="{StaticResource Btn.Canvas}">
    <Setter Property="Width" Value="40"/><Setter Property="Height" Value="32"/>
    <!-- 창 맨 위에 닿으므로 포커스 테두리를 안쪽에 그린다(바깥에 그리면 위가 창 밖으로 잘림, design.md 5.3) -->
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
  </Style>
  <Style x:Key="T.TitleActionIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="14"/></Style>
  <Style x:Key="Btn.Status" TargetType="Button" BasedOn="{StaticResource Btn.Canvas}">
    <Setter Property="FlowDirection" Value="LeftToRight"/>
    <Setter Property="Width" Value="Auto"/><Setter Property="Height" Value="{DynamicResource F.Height.StatusBar}"/>
    <Setter Property="Padding" Value="8,0"/><Setter Property="HorizontalAlignment" Value="Left"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Caption.Weight}"/>
  </Style>
  <Style x:Key="Shell.StatusText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    <Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"/>
  </Style>
  <Style x:Key="Shell.StatusIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}">
    <Setter Property="FontSize" Value="12"/><Setter Property="Width" Value="12"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Setter Property="Margin" Value="0,0,4,0"/>
  </Style>
  <DataTemplate x:Key="Shell.StatusItem">
    <Grid>
      <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
      <TextBlock x:Name="Icon" Style="{DynamicResource Shell.StatusIcon}" VerticalAlignment="Center"/>
      <TextBlock x:Name="Text" Grid.Column="1" Style="{DynamicResource Shell.StatusText}" VerticalAlignment="Center"/>
    </Grid>
  </DataTemplate>
  <Style x:Key="Shell.StatusBar" TargetType="StatusBar">
    <Setter Property="Height" Value="{DynamicResource F.Height.StatusBar}"/>
    <Setter Property="Padding" Value="0"/><Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="ItemsPanel"><Setter.Value><ItemsPanelTemplate><Grid/></ItemsPanelTemplate></Setter.Value></Setter>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="StatusBar">
      <Border Background="{TemplateBinding Background}"><ItemsPresenter/></Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Shell.StatusBarItem" TargetType="StatusBarItem">
    <Setter Property="Padding" Value="0"/>
    <Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="VerticalContentAlignment" Value="Stretch"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="StatusBarItem">
      <ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Stretch"/>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 보조 창 제목: 내용 자리(왼쪽 8) 안에서 메인 창과 같이 왼쪽 8 · 위아래 12 → 창 기준 x=16 (디자인 8절) -->
  <Style x:Key="Utility.PageHeader" TargetType="DockPanel"><Setter Property="Margin" Value="8,12,0,12"/></Style>
  <Style x:Key="Shell.NavSeparator" TargetType="Border">
    <Setter Property="Width" Value="24"/><Setter Property="Height" Value="1"/>
    <Setter Property="Margin" Value="0,8"/><Setter Property="HorizontalAlignment" Value="Center"/>
    <Setter Property="Background" Value="{DynamicResource B.Border.Muted}"/>
  </Style>
  <Style x:Key="T.NavIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
  </Style>
  <Style x:Key="Nav.Dot" TargetType="Ellipse">
    <Setter Property="Width" Value="6"/><Setter Property="Height" Value="6"/>
    <Setter Property="Fill" Value="{DynamicResource B.Status.Warning.Icon}"/>
    <Setter Property="VerticalAlignment" Value="Center"/><Setter Property="HorizontalAlignment" Value="Right"/>
    <Setter Property="Visibility" Value="Collapsed"/>
  </Style>
  <DataTemplate x:Key="Shell.NavItem">
      <Grid Width="16" Height="16" VerticalAlignment="Center" HorizontalAlignment="Center">
        <TextBlock x:Name="Icon" Style="{DynamicResource T.NavIcon}"/>
        <Ellipse x:Name="IconDot" Style="{DynamicResource Nav.Dot}" VerticalAlignment="Top" Margin="0,-7,-7,0"/>
      </Grid>
  </DataTemplate>
  <DataTemplate x:Key="Shell.SidePanel">
    <Grid Panel.ZIndex="1">
      <Border x:Name="Expanded" Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Default}" CornerRadius="{DynamicResource F.Radius.Card}">
        <DockPanel>
          <DockPanel x:Name="Header" DockPanel.Dock="Top" Height="{DynamicResource F.Height.Header}" LastChildFill="True" Margin="8,0,8,0">
            <Button x:Name="Collapse" DockPanel.Dock="Left" Style="{DynamicResource Sidebar.Collapse}">
              <TextBlock x:Name="CollapseGlyph" Style="{DynamicResource T.Icon}"/>
            </Button>
            <TextBlock x:Name="Title" Style="{DynamicResource T.Dialog}" Margin="4,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
          </DockPanel>
          <ContentControl x:Name="Content" Focusable="False"/>
        </DockPanel>
      </Border>
      <Border x:Name="Rail" Width="{DynamicResource F.SidePanel.RailWidth}" Background="{DynamicResource B.Bg.Surface}" CornerRadius="{DynamicResource F.Radius.Card}">
        <StackPanel VerticalAlignment="Top">
          <Grid Height="{DynamicResource F.Height.Header}">
            <Button x:Name="Open" Style="{DynamicResource Btn.Icon}" VerticalAlignment="Center">
              <TextBlock x:Name="OpenGlyph" Style="{DynamicResource T.Icon}"/>
            </Button>
          </Grid>
          <!-- 접혀도 닿아야 하는 핵심 명령(일정 +)을 탭이 넣는 자리. 레일 제목 줄 바로 아래, 아이콘 단추 28 -->
          <StackPanel x:Name="RailItems"/>
        </StackPanel>
      </Border>
    </Grid>
  </DataTemplate>
  <Style x:Key="Btn.Close" TargetType="Button" BasedOn="{StaticResource Btn.Chrome}">

  </Style>

  <Style x:Key="Nav" TargetType="RadioButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Margin" Value="0"/>
    <Setter Property="Padding" Value="8,0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
      <Grid>
        <Border Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="False"/></Border>
        <Border x:Name="SelectedBar" Width="3" Height="16" CornerRadius="1.5" Background="{DynamicResource B.Accent}" HorizontalAlignment="Left" VerticalAlignment="Center" Visibility="Collapsed"/>
      </Grid>
      <ControlTemplate.Triggers><Trigger Property="IsChecked" Value="True"><Setter TargetName="SelectedBar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
      <Trigger Property="IsChecked" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
      </Trigger>
    </Style.Triggers>
  </Style>

  <!-- 나눔 버튼(디자인 7절): 옅은 바탕(Seg.Box) 안에서 고른 칸(Seg)만 흰 면 + 선 1 + 강조 글자 600. 설정 · 메모 모드 줄 · 작업계획서 · 인프라 · 인쇄가 모두 이 둘을 바탕으로 한다 -->
  <Style x:Key="Seg.Box" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Setter Property="Padding" Value="2"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <!-- 고르면 글자가 굵어진다. 굵은 글자 폭을 늘 잡아 두어 옆 칸이 밀리지 않게 한다(글자만 있는 칸) -->
  <DataTemplate x:Key="Seg.Text">
    <Grid><TextBlock Text="{Binding}" HorizontalAlignment="Center"/><TextBlock Text="{Binding}" FontWeight="{DynamicResource F.BodyStrong.Weight}" Visibility="Hidden"/></Grid>
  </DataTemplate>
  <Style x:Key="Seg" TargetType="RadioButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderBrush" Value="Transparent"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="ContentTemplate" Value="{StaticResource Seg.Text}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Subtle}"/>
        <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Subtle}"/></Trigger>
      <Trigger Property="IsChecked" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
        <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
        <Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
        <Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
      </Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>

  <Style x:Key="Swatch" TargetType="RadioButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Margin" Value="0,0,8,0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
      <Border x:Name="Bd" Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Strong}" BorderThickness="1" CornerRadius="4" Padding="8,0">
        <DockPanel>
          <Border DockPanel.Dock="Left" Width="16" Height="16" CornerRadius="2" Background="{TemplateBinding Background}" VerticalAlignment="Center"/>
          <ContentPresenter Margin="8,0,0,0" VerticalAlignment="Center" RecognizesAccessKey="False"/>
        </DockPanel>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Bd" Property="BorderThickness" Value="2"/></Trigger>
        <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>

  <Style x:Key="Input" TargetType="TextBox">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Padding" Value="10,0"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="VerticalContentAlignment" Value="Center"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Body.LineHeight}"/>
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
    <Setter Property="Validation.ErrorTemplate" Value="{x:Null}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4">
        <Grid>
          <ScrollViewer x:Name="PART_ContentHost" Focusable="False" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/>
          <TextBlock x:Name="ErrorIcon" Text="&#xEB90;" FontFamily="{DynamicResource Font.Icon}" FontSize="16" Foreground="{DynamicResource B.Status.Error.Icon}" HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,10,0" Visibility="Collapsed"/>
        </Grid>
      </Border>
      <ControlTemplate.Triggers><Trigger Property="Validation.HasError" Value="True"><Setter TargetName="ErrorIcon" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/></Trigger>
      <Trigger Property="Validation.HasError" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Status.Error.Icon}"/><Setter Property="Padding" Value="10,0,32,0"/><Setter Property="ToolTip" Value="{Binding RelativeSource={RelativeSource Self}, Path=(Validation.Errors)[0].ErrorContent}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/><Setter Property="Opacity" Value="1"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Input.Hint" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Setter Property="Margin" Value="10,0,0,0"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="IsHitTestVisible" Value="False"/>
  </Style>
  <Style x:Key="Reader" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="IsReadOnly" Value="True"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Padding" Value="0"/>
    <Setter Property="TextWrapping" Value="Wrap"/>
    <Setter Property="AcceptsReturn" Value="True"/>
    <Setter Property="VerticalContentAlignment" Value="Top"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
      <Style.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderThickness" Value="0"/></Trigger></Style.Triggers>
  </Style>
  <!-- 실행 출력: 코드 바탕의 읽기 전용 여러 줄. 줄을 바꾸지 않고 가로로 스크롤한다 (스크립트 출력 등) -->
  <Style x:Key="Output" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="IsReadOnly" Value="True"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/>
    <Setter Property="Padding" Value="12"/>
    <Setter Property="TextWrapping" Value="NoWrap"/>
    <Setter Property="AcceptsReturn" Value="True"/>
    <Setter Property="VerticalContentAlignment" Value="Top"/>
    <Setter Property="HorizontalScrollBarVisibility" Value="Auto"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
  </Style>

  <!-- 고르기 칸(ComboBox): 입력칸과 같은 테두리 · 높이 · 모서리. 펼친 목록은 카드 모양 -->
  <Style x:Key="Combo.Item" TargetType="ComboBoxItem">
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBoxItem">
      <Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center"/></Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsHighlighted" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Combo" TargetType="ComboBox">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
    <Setter Property="Background" Value="{DynamicResource B.Card}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.InputBorder}"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Padding" Value="10,0,32,0"/>
    <Setter Property="ItemContainerStyle" Value="{StaticResource Combo.Item}"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="ComboBox">
          <Grid>
            <ToggleButton Focusable="False" ClickMode="Press"
                          IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
              <ToggleButton.Template>
                <ControlTemplate TargetType="ToggleButton">
                  <Border x:Name="Bd" CornerRadius="4" BorderThickness="{Binding BorderThickness, RelativeSource={RelativeSource AncestorType=ComboBox}}"
                          Background="{Binding Background, RelativeSource={RelativeSource AncestorType=ComboBox}}"
                          BorderBrush="{Binding BorderBrush, RelativeSource={RelativeSource AncestorType=ComboBox}}">
                    <TextBlock Text="&#xE70D;" FontFamily="{DynamicResource Font.Icon}" FontSize="12" Foreground="{DynamicResource B.SubText}"
                               HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,12,0"/>
                  </Border>
                </ControlTemplate>
              </ToggleButton.Template>
            </ToggleButton>
            <ContentPresenter IsHitTestVisible="False" Margin="{TemplateBinding Padding}" VerticalAlignment="Center" HorizontalAlignment="Left"
                              Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"/>
            <Popup x:Name="PART_Popup" Placement="Bottom" AllowsTransparency="True" Focusable="False" PopupAnimation="None"
                   IsOpen="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
              <Border Background="{DynamicResource B.Card}" BorderBrush="{DynamicResource B.Border}" BorderThickness="1" CornerRadius="8"
                      Padding="0,4" Margin="0,4,0,0" MaxHeight="{TemplateBinding MaxDropDownHeight}"
                      MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}">
                <ScrollViewer><ItemsPresenter/></ScrollViewer>
              </Border>
            </Popup>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocusWithin" Value="True">
              <Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/>
            </Trigger>
            <Trigger Property="IsEnabled" Value="False">
              <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/><Setter Property="Opacity" Value="1"/>
            </Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>

  <!-- 끝을 알 수 없는 진행 표시: 얇은 막대 -->
  <Style x:Key="Busy" TargetType="ProgressBar">
    <Setter Property="Height" Value="4"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Accent}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="IsIndeterminate" Value="True"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ProgressBar"><Grid Background="{TemplateBinding Background}"><Border x:Name="PART_Track"/><Border x:Name="PART_Indicator" Width="32" HorizontalAlignment="Left" Background="{TemplateBinding Foreground}" CornerRadius="2"/></Grid></ControlTemplate></Setter.Value></Setter>
  </Style>

  <Style x:Key="Row" TargetType="ListBoxItem">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="Margin" Value="0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="HorizontalContentAlignment" Value="Stretch"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
      <Grid>
        <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center"/></Border>
        <Border x:Name="SelectedBar" Width="3" Height="16" CornerRadius="1.5" Background="{DynamicResource B.Accent}" HorizontalAlignment="Left" VerticalAlignment="Center" Visibility="Collapsed"/>
      </Grid>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="SelectedBar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <MultiTrigger><MultiTrigger.Conditions><Condition Property="IsMouseOver" Value="True"/><Condition Property="IsMouseCaptured" Value="True"/></MultiTrigger.Conditions><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></MultiTrigger>
      <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="List" TargetType="ListBox">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="ItemContainerStyle" Value="{StaticResource Row}"/>
    <Setter Property="ScrollViewer.HorizontalScrollBarVisibility" Value="Disabled"/>
    <Setter Property="ScrollViewer.CanContentScroll" Value="True"/>
    <Setter Property="VirtualizingPanel.IsVirtualizing" Value="True"/>
    <Setter Property="VirtualizingPanel.VirtualizationMode" Value="Recycling"/>
    <Setter Property="ItemsPanel"><Setter.Value><ItemsPanelTemplate><VirtualizingStackPanel/></ItemsPanelTemplate></Setter.Value></Setter>
  </Style>
  <!-- 메모 탭 폭: 글자에 맞추되 최소 · 최대 폭 안. 줄에 다 안 들어가면 메모 화면이 넓은 탭부터 MaxWidth를 최소 폭까지 낮춘다 -->
  <sys:Double x:Key="F.MemoTab.MinWidth">120</sys:Double>
  <sys:Double x:Key="F.MemoTab.MaxWidth">240</sys:Double>
  <!-- 메모 탭 하나. 선택 표시는 바탕 + 아래 가운데 막대(3 × 16). 막대 색은 BorderBrush로 받는다
       Memo.Tab: 선택 안 됨 · Memo.Tab.Current: 포커스가 있는 칸의 지금 탭 · Memo.Tab.Selected: 다른 칸의 지금 탭(덜 강조) -->
  <!-- 카드 안 머리줄 56: 문서 · 활성 작업. 일정 · 근태는 전용 스타일에 같은 값을 쓴다 -->
  <Style x:Key="Card.Head" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="16,0,16,0"/></Style>
  <Style x:Key="Card.Body" TargetType="Grid"><Setter Property="Margin" Value="16,0,16,0"/></Style>
  <Style x:Key="Card.Foot" TargetType="DockPanel"><Setter Property="Margin" Value="16,8,16,12"/></Style>

  <!-- 트리 (문서 탭 폴더 등): 펼침 화살표 + 목록 행과 같은 둥근 바탕 -->
  <Style x:Key="TreeExpander" TargetType="ToggleButton">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="Width" Value="20"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="ToggleButton">
          <Border Background="Transparent">
            <TextBlock x:Name="Glyph" Text="&#xE76C;" FontFamily="{DynamicResource Font.Icon}" FontSize="10"
                       Foreground="{DynamicResource B.SubText}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsChecked" Value="True"><Setter TargetName="Glyph" Property="Text" Value="&#xE70D;"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style x:Key="TreeItem" TargetType="TreeViewItem">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Padding" Value="8,0"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="TreeViewItem">
          <StackPanel>
            <Grid>
              <Border x:Name="Bd" Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"
                      MinHeight="{DynamicResource F.Height.Compact}" BorderBrush="Transparent" BorderThickness="1">
                <DockPanel>
                  <ToggleButton x:Name="Expander" DockPanel.Dock="Left" Style="{StaticResource TreeExpander}" ClickMode="Press"
                                IsChecked="{Binding IsExpanded, RelativeSource={RelativeSource TemplatedParent}}"/>
                  <ContentPresenter ContentSource="Header" VerticalAlignment="Center" Margin="4,0,0,0" RecognizesAccessKey="False"/>
                </DockPanel>
              </Border>
              <Border x:Name="SelectedBar" Width="3" Height="16" CornerRadius="1.5" Background="{DynamicResource B.Accent}" HorizontalAlignment="Left" VerticalAlignment="Center" Visibility="Collapsed" IsHitTestVisible="False"/>
            </Grid>
            <ItemsPresenter x:Name="ItemsHost" Margin="16,0,0,0" Visibility="Collapsed"/>
          </StackPanel>
          <ControlTemplate.Triggers>
            <Trigger Property="IsExpanded" Value="True"><Setter TargetName="ItemsHost" Property="Visibility" Value="Visible"/></Trigger>
            <Trigger Property="HasItems" Value="False"><Setter TargetName="Expander" Property="Visibility" Value="Hidden"/></Trigger>
            <Trigger SourceName="Bd" Property="IsMouseOver" Value="True">
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Hover}"/>
            </Trigger>
            <Trigger Property="IsSelected" Value="True">
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.AccentSoft}"/>
              <Setter TargetName="SelectedBar" Property="Visibility" Value="Visible"/>
            </Trigger>
            <MultiTrigger>
              <MultiTrigger.Conditions>
                <Condition Property="IsSelected" Value="True"/>
                <Condition Property="IsKeyboardFocusWithin" Value="True"/>
              </MultiTrigger.Conditions>
              <Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
            </MultiTrigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style x:Key="Tree" TargetType="TreeView">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="ItemContainerStyle" Value="{StaticResource TreeItem}"/>
    <Setter Property="ScrollViewer.HorizontalScrollBarVisibility" Value="Disabled"/>
  </Style>

  <!-- 체크 상자: 표의 선택 상자(Task.Check)와 같은 16 상자 + 오른쪽 글자. 글자를 눌러도 바뀐다 -->
  <Style x:Key="Check" TargetType="CheckBox">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="VerticalContentAlignment" Value="Center"/>
    <Setter Property="Margin" Value="0,4"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Checklist}"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
      <Border x:Name="HitArea" Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <DockPanel>
          <Border x:Name="Box" DockPanel.Dock="Left" Width="16" Height="16" CornerRadius="2" Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Control}" BorderThickness="1" VerticalAlignment="Center">
            <Grid><TextBlock x:Name="Mark" Text="&#xE73E;" FontFamily="{DynamicResource Font.Icon}" FontSize="12" Foreground="{DynamicResource B.OnAccent}" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/><Border x:Name="Dash" Width="8" Height="2" Background="{DynamicResource B.OnAccent}" Visibility="Collapsed"/></Grid>
          </Border>
          <ContentPresenter Margin="10,0,0,0" VerticalAlignment="Center" RecognizesAccessKey="False"/>
        </DockPanel>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="HitArea" Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="HitArea" Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsChecked" Value="{x:Null}"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Dash" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter TargetName="Mark" Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
      </Trigger></Style.Triggers>
  </Style>

  <!-- 스크롤 막대: 화살표 없이 둥근 손잡이만. 막대 폭은 늘 12(누르고 잡는 자리)이고, 손잡이는 평소 4, 막대에 올리거나 끄는 동안 8로 그린다.
       오른쪽(가로 막대는 아래쪽) 끝에서 2 띄운 자리에 붙어 안쪽으로만 굵어진다. 키 없는 스타일이라 창 안의 모든 스크롤에 쓰인다 -->
  <Style x:Key="Scroll.Thumb" TargetType="Thumb">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="Thumb">
          <Border Background="Transparent">
            <Border x:Name="Bd" Width="4" HorizontalAlignment="Right" Margin="0,0,2,0" Background="{DynamicResource B.Border.Control}" CornerRadius="{DynamicResource F.Radius.Small}"/>
          </Border>
          <ControlTemplate.Triggers>
            <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=ScrollBar}}" Value="True">
              <Setter TargetName="Bd" Property="Width" Value="8"/><Setter TargetName="Bd" Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Text.Tertiary}"/>
            </DataTrigger>
            <Trigger Property="IsDragging" Value="True">
              <Setter TargetName="Bd" Property="Width" Value="8"/><Setter TargetName="Bd" Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Text.Secondary}"/>
            </Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style x:Key="Scroll.ThumbWide" TargetType="Thumb">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="Thumb">
          <Border Background="Transparent">
            <Border x:Name="Bd" Height="4" VerticalAlignment="Bottom" Margin="0,0,0,2" Background="{DynamicResource B.Border.Control}" CornerRadius="{DynamicResource F.Radius.Small}"/>
          </Border>
          <ControlTemplate.Triggers>
            <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=ScrollBar}}" Value="True">
              <Setter TargetName="Bd" Property="Height" Value="8"/><Setter TargetName="Bd" Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Text.Tertiary}"/>
            </DataTrigger>
            <Trigger Property="IsDragging" Value="True">
              <Setter TargetName="Bd" Property="Height" Value="8"/><Setter TargetName="Bd" Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Text.Secondary}"/>
            </Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style x:Key="Scroll.Page" TargetType="RepeatButton">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="IsTabStop" Value="False"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="RepeatButton"><Border Background="Transparent"/></ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style TargetType="ScrollBar">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Width" Value="12"/>
    <Setter Property="MinWidth" Value="12"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="ScrollBar">
          <Border Background="{TemplateBinding Background}">
            <Track x:Name="PART_Track" IsDirectionReversed="True" Margin="0,2">
              <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource Scroll.Page}" Command="ScrollBar.PageUpCommand"/></Track.DecreaseRepeatButton>
              <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource Scroll.Page}" Command="ScrollBar.PageDownCommand"/></Track.IncreaseRepeatButton>
              <Track.Thumb><Thumb Style="{StaticResource Scroll.Thumb}"/></Track.Thumb>
            </Track>
          </Border>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
    <Style.Triggers>
      <Trigger Property="Orientation" Value="Horizontal">
        <Setter Property="Width" Value="Auto"/>
        <Setter Property="MinWidth" Value="0"/>
        <Setter Property="Height" Value="12"/>
        <Setter Property="MinHeight" Value="12"/>
        <Setter Property="Template">
          <Setter.Value>
            <ControlTemplate TargetType="ScrollBar">
              <Border Background="{TemplateBinding Background}">
                <Track x:Name="PART_Track" Margin="2,0">
                  <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource Scroll.Page}" Command="ScrollBar.PageLeftCommand"/></Track.DecreaseRepeatButton>
                  <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource Scroll.Page}" Command="ScrollBar.PageRightCommand"/></Track.IncreaseRepeatButton>
                  <Track.Thumb><Thumb Style="{StaticResource Scroll.ThumbWide}"/></Track.Thumb>
                </Track>
              </Border>
            </ControlTemplate>
          </Setter.Value>
        </Setter>
      </Trigger>
    </Style.Triggers>
  </Style>
  <!-- 기본 모양과 같고, 가로 · 세로 막대가 만나는 모서리만 회색 칸 대신 비워 둔다 -->
  <Style TargetType="ScrollViewer">
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="ScrollViewer">
          <Grid Background="{TemplateBinding Background}">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
            <ScrollContentPresenter x:Name="PART_ScrollContentPresenter" Margin="{TemplateBinding Padding}"
                                    CanContentScroll="{TemplateBinding CanContentScroll}" CanHorizontallyScroll="False" CanVerticallyScroll="False"
                                    Content="{TemplateBinding Content}" ContentTemplate="{TemplateBinding ContentTemplate}"/>
            <ScrollBar x:Name="PART_VerticalScrollBar" Grid.Column="1" AutomationProperties.AutomationId="VerticalScrollBar" Cursor="Arrow"
                       Minimum="0" Maximum="{TemplateBinding ScrollableHeight}" ViewportSize="{TemplateBinding ViewportHeight}"
                       Value="{Binding VerticalOffset, Mode=OneWay, RelativeSource={RelativeSource TemplatedParent}}"
                       Visibility="{TemplateBinding ComputedVerticalScrollBarVisibility}"/>
            <ScrollBar x:Name="PART_HorizontalScrollBar" Grid.Row="1" Orientation="Horizontal" AutomationProperties.AutomationId="HorizontalScrollBar" Cursor="Arrow"
                       Minimum="0" Maximum="{TemplateBinding ScrollableWidth}" ViewportSize="{TemplateBinding ViewportWidth}"
                       Value="{Binding HorizontalOffset, Mode=OneWay, RelativeSource={RelativeSource TemplatedParent}}"
                       Visibility="{TemplateBinding ComputedHorizontalScrollBarVisibility}"/>
          </Grid>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <!-- 설정 · 도움말 하위 탭 하나의 스크롤 면. 탭을 누르면 WPF가 내용의 첫 포커스 자리로 포커스를 옮기는데,
       이 면이 그 자리가 되어 맨 위(스크롤 0)에서 시작한다. 중간의 단추가 포커스를 받아 스크롤이 내려가지 않게(11-22 실사용 보고 12) -->
  <Style x:Key="Page.TabScroll" TargetType="ScrollViewer" BasedOn="{StaticResource {x:Type ScrollViewer}}">
    <Setter Property="Focusable" Value="True"/>
    <Setter Property="IsTabStop" Value="True"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
    <Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/>
  </Style>

  <!-- 값 고르기 막대(Slider, 가로): 높이 4 막대 + 지름 20 손잡이. 고른 쪽은 강조색 -->
  <Style x:Key="Range.Fill" TargetType="RepeatButton">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="IsTabStop" Value="False"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="RepeatButton">
          <Grid Background="Transparent"><Border Height="4" CornerRadius="2" Background="{TemplateBinding Background}" VerticalAlignment="Center"/></Grid>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style x:Key="Range.Thumb" TargetType="Thumb">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.InputBorder}"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="Thumb">
          <Grid Width="20" Height="20">
            <Ellipse x:Name="Ring" Fill="{DynamicResource B.Card}" Stroke="{TemplateBinding BorderBrush}" StrokeThickness="1"/>
            <Ellipse x:Name="Dot" Width="12" Height="12" Fill="{DynamicResource B.Accent}"/>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Dot" Property="Width" Value="14"/><Setter TargetName="Dot" Property="Height" Value="14"/></Trigger>
            <Trigger Property="IsDragging" Value="True"><Setter TargetName="Dot" Property="Width" Value="10"/><Setter TargetName="Dot" Property="Height" Value="10"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style x:Key="Range" TargetType="Slider">
    <Setter Property="MinHeight" Value="32"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="Slider">
          <Grid Background="Transparent">
            <Track x:Name="PART_Track">
              <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource Range.Fill}" Background="{DynamicResource B.Accent}" Command="Slider.DecreaseLarge"/></Track.DecreaseRepeatButton>
              <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource Range.Fill}" Background="{DynamicResource B.InputBorder}" Command="Slider.IncreaseLarge"/></Track.IncreaseRepeatButton>
              <Track.Thumb><Thumb x:Name="Thumb" Style="{StaticResource Range.Thumb}"/></Track.Thumb>
            </Track>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Thumb" Property="BorderBrush" Value="{DynamicResource B.Text}"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="1"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>

  <!-- 옛 Overlay.Shadow 이름은 호환용이다. 2판은 효과 없이 면·선만 둔다. -->
  <Style x:Key="Overlay.Shadow" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Overlay}"/>
  </Style>

  <!-- 메모 실시간 편집: 고치는 블록 자리에 들어가는 원문 입력칸(섬). 그린 글과 같은 글꼴 · 줄 높이 -->
  <Style x:Key="Memo.Island" TargetType="TextBox">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Padding" Value="0"/>
    <Setter Property="Margin" Value="0"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
    <Setter Property="CaretBrush" Value="{DynamicResource B.Text}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.Body.LineHeight}"/>
    <Setter Property="TextBlock.LineStackingStrategy" Value="BlockLineHeight"/>
    <Setter Property="TextWrapping" Value="Wrap"/>
    <Setter Property="AcceptsReturn" Value="True"/>
    <Setter Property="AcceptsTab" Value="True"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Disabled"/>
    <Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/>
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="IsInactiveSelectionHighlightEnabled" Value="True"/>
    <Setter Property="HorizontalAlignment" Value="Stretch"/>
  </Style>
  <!-- [[ 자동 완성 팝업: 떠 있는 패널(모서리 8 · 테두리). 항목은 포커스를 받지 않는다(입력칸에 커서를 둔 채 고름) -->
  <Style x:Key="Memo.Suggest" TargetType="Border">
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Overlay}"/>
    <Setter Property="Background" Value="{DynamicResource B.Card}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Padding" Value="4"/>
    <Setter Property="MinWidth" Value="240"/>
    <Setter Property="MaxWidth" Value="400"/>
  </Style>
  <!-- 표 칸: 바탕은 행이 칠한다. 활성 작업 · 근태가 같이 쓴다 -->
  <!-- 칸 포커스는 키보드로 옮겼을 때만 칸 안쪽에 그린다(FocusVisualStyle). 줄을 누르면 줄 선택만 보인다(11-22 실사용 보고 23) -->
  <Style x:Key="Task.Cell" TargetType="DataGridCell">
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="DataGridCell"><Border Padding="{TemplateBinding Padding}" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}"><ContentPresenter VerticalAlignment="Center"/></Border></ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 표 머리: 바탕 없이 작은 글자 + 아래 선. 활성 작업 · 근태가 같이 쓴다 -->
  <Style x:Key="Task.Header" TargetType="DataGridColumnHeader">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Caption.Weight}"/>
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
  </Style>
  <Style x:Key="Task.HeaderRight" TargetType="DataGridColumnHeader" BasedOn="{StaticResource Task.Header}"><Setter Property="HorizontalContentAlignment" Value="Right"/></Style>
  <Style x:Key="Task.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="TextWrapping" Value="NoWrap"/>
    <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="ToolTip" Value="{Binding RelativeSource={RelativeSource Self}, Path=Text}"/>
    <Style.Triggers><Trigger Property="Text" Value=""><Setter Property="ToolTip" Value="{x:Null}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 메모 읽기 보기의 제목. 편집 보기의 제목 칸(Input.Title)과 글자 · 높이 · 글자 자리가 같아 보기를 바꿔도 본문이 움직이지 않는다:
       안쪽 여백 = 제목 칸 여백 2 + 입력칸 글자 여백 좌우 2 + 아래 선 1. 제목 칸처럼 한 줄이고 넘치면 말줄임 + 툴팁 -->
  <!-- 첫 설정 화면의 행: 라벨↔값 12, 행 사이 12. 설정 창의 행은 Setting.Row(표 묶음) -->
  <Style x:Key="Setup.Row" TargetType="Grid"><Setter Property="Margin" Value="0,6"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/></Style>
  <Style x:Key="Setting.Label" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="0,0,12,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Setting.Time" TargetType="TextBox" BasedOn="{StaticResource Input}"><Setter Property="Width" Value="88"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/></Style>
  <Style x:Key="Setting.Combo" TargetType="ComboBox" BasedOn="{StaticResource Combo}"><Setter Property="Width" Value="160"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <Style x:Key="Setting.ComboWide" TargetType="ComboBox" BasedOn="{StaticResource Combo}"><Setter Property="Width" Value="248"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <Style x:Key="Row.TwoLine" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Row2}"/>
  </Style>
  <!-- 업무 「최근 실행」: 두 줄 행(배지 + 시각 줄) 48. 행 안쪽 12 + 목록 테두리 안쪽 1만큼 좌우로 내밀어 글자가 「최근 실행」 제목과 같은 x에서
       시작한다. 위 12는 제목과의 사이(설명 패널의 사이 12와 같음). 이 여백을 쓰려면 패널에 Add-WtChild 없이 넣는다(Add-WtChild는 여백을 직접 정함) -->
  <Style x:Key="Workflows.RunList" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="Margin" Value="-13,12,-13,0"/>
    <Setter Property="ItemContainerStyle" Value="{StaticResource Row.TwoLine}"/>
  </Style>
  <Style x:Key="T.CaptionMuted" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
  </Style>
  <Style x:Key="Checklist.Row" TargetType="CheckBox" BasedOn="{StaticResource Check}">
    <Setter Property="Margin" Value="0"/>
    <Style.Triggers><Trigger Property="IsChecked" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Trigger><Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 반복 재활용 체크리스트 공통 부품(디자인 3판 2~5·7절 토큰, 탭 이름 없음) -->
  <Style x:Key="Checklist.Section" TargetType="StackPanel"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Checklist.Block" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Setter Property="Padding" Value="8"/><Setter Property="Margin" Value="0,0,0,8"/>
  </Style>
  <Style x:Key="Checklist.Head" TargetType="DockPanel"><Setter Property="MinHeight" Value="24"/><Setter Property="Margin" Value="0,0,0,6"/></Style>
  <Style x:Key="Checklist.ProgressBadge" TargetType="Border">
    <Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="6,0"/>
    <Setter Property="Margin" Value="6,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/>
  </Style>
  <Style x:Key="Checklist.ProgressBadgeDone" TargetType="Border" BasedOn="{StaticResource Checklist.ProgressBadge}">
    <Setter Property="Background" Value="{DynamicResource B.Status.Success.Bg}"/>
  </Style>
  <Style x:Key="Checklist.ProgressText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/>
  </Style>
  <Style x:Key="Checklist.ProgressTextDone" TargetType="TextBlock" BasedOn="{StaticResource Checklist.ProgressText}">
    <Setter Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/>
  </Style>
  <Style x:Key="Checklist.ActionLink" TargetType="Button" BasedOn="{StaticResource Btn.Link}">
    <Setter Property="MinHeight" Value="24"/><Setter Property="Height" Value="24"/><Setter Property="Padding" Value="4,0"/><Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Checklist.ActionLinkMuted" TargetType="Button" BasedOn="{StaticResource Checklist.ActionLink}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
  </Style>
  <Style x:Key="Checklist.SourceBox" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Setter Property="Padding" Value="6,4,2,2"/><Setter Property="Margin" Value="0,0,0,8"/>
  </Style>
  <Style x:Key="Checklist.SourceIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}">
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
    <Setter Property="Margin" Value="0,0,4,0"/><Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Checklist.SourceText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/>
  </Style>
  <Style x:Key="Checklist.SourceCaption" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}">
    <Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/>
  </Style>
  <Style x:Key="Checklist.BarTrack" TargetType="Border">
    <Setter Property="Height" Value="4"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Small}"/>
    <Setter Property="Background" Value="{DynamicResource B.Border.Muted}"/><Setter Property="Margin" Value="0,0,0,8"/>
  </Style>
  <Style x:Key="Checklist.BarFill" TargetType="Border">
    <Setter Property="Height" Value="4"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Small}"/>
    <Setter Property="Background" Value="{DynamicResource B.Accent}"/>
  </Style>
  <Style x:Key="Checklist.BarFillDone" TargetType="Border" BasedOn="{StaticResource Checklist.BarFill}">
    <Setter Property="Background" Value="{DynamicResource B.Status.Success.Icon}"/>
  </Style>
  <Style x:Key="Checklist.ItemRow" TargetType="CheckBox" BasedOn="{StaticResource Checklist.Row}">
    <Setter Property="MinHeight" Value="28"/><Setter Property="Height" Value="Auto"/><Setter Property="Padding" Value="0,4"/><Setter Property="VerticalContentAlignment" Value="Top"/>
  </Style>
  <Style x:Key="Checklist.ItemText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Checklist.RowBadge" TargetType="Border">
    <Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="6,0"/>
    <Setter Property="Margin" Value="4,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/>
  </Style>
  <Style x:Key="Checklist.RowBadgeDone" TargetType="Border" BasedOn="{StaticResource Checklist.RowBadge}">
    <Setter Property="Background" Value="{DynamicResource B.Status.Success.Bg}"/>
  </Style>
  <Style x:Key="Checklist.RowBadgeText" TargetType="TextBlock" BasedOn="{StaticResource Checklist.ProgressText}"/>
  <Style x:Key="Checklist.RowBadgeTextDone" TargetType="TextBlock" BasedOn="{StaticResource Checklist.RowBadgeText}">
    <Setter Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/>
  </Style>
  <Style x:Key="Chip" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Chip}"/>
    <Setter Property="Padding" Value="8,0"/>
  </Style>
  <Style x:Key="Chip.Filter" TargetType="Border">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.FilterChip}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <MultiTrigger><MultiTrigger.Conditions><Condition Property="IsMouseOver" Value="True"/><Condition Property="IsMouseCaptureWithin" Value="True"/></MultiTrigger.Conditions><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></MultiTrigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Chip.Remove" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="20"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.FilterChip}"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/>
    <Setter Property="FontSize" Value="10"/>
    <Setter Property="Content" Value="&#xE711;"/>
  </Style>
  <!-- 홈 2판 7·8절 전용 부품. 기능 모듈은 이 모양과 치수만 쓴다. -->
  <Style x:Key="Home.Head" TargetType="StackPanel"><Setter Property="Margin" Value="8,20,8,16"/></Style>
  <Style x:Key="Home.Card" TargetType="Border" BasedOn="{StaticResource Card}"/>
  <Style x:Key="Home.NextPill" TargetType="Border"><Setter Property="Height" Value="22"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Background" Value="{DynamicResource B.Accent}"/></Style>
  <Style x:Key="Home.NextPillText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Home.Tile" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Height" Value="48"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="-8,0"/>
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/>
    <Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Home.CalendarDay" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Width" Value="40"/><Setter Property="Height" Value="32"/><Setter Property="MinHeight" Value="32"/>
    <Setter Property="Padding" Value="0"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Background" Value="Transparent"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="1"/></Trigger></Style.Triggers>
  </Style>
  <DataTemplate x:Key="Home.DayCell">
    <Button Style="{DynamicResource Home.CalendarDay}">
      <Border Width="22" Height="22" CornerRadius="11">
        <TextBlock Style="{DynamicResource T.Sub}" TextAlignment="Center" VerticalAlignment="Center"/>
      </Border>
    </Button>
  </DataTemplate>
  <Style x:Key="Home.PinMenuItem" TargetType="MenuItem">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/>
    <Setter Property="MinHeight" Value="32"/><Setter Property="Padding" Value="12,0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <!-- 왼쪽 아이콘 자리(디자인 7절 「메뉴」): Icon이 있을 때만 16 + 간격 12를 잡는다. 없으면 접혀서 글자가 왼쪽 12에서 시작한다(아이콘 없는 메뉴 모양 그대로) -->
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="MenuItem">
      <Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}" CornerRadius="4">
        <DockPanel LastChildFill="True"><ContentPresenter x:Name="IconSlot" DockPanel.Dock="Left" ContentSource="Icon" Margin="0,0,12,0" VerticalAlignment="Center"/>
          <TextBlock DockPanel.Dock="Right" Text="{TemplateBinding InputGestureText}" Margin="12,0,0,0" VerticalAlignment="Center" Style="{StaticResource T.Sub}"/>
          <ContentPresenter ContentSource="Header" VerticalAlignment="Center" RecognizesAccessKey="True"/>
        </DockPanel>
      </Border>
      <ControlTemplate.Triggers><Trigger Property="Icon" Value="{x:Null}"><Setter TargetName="IconSlot" Property="Visibility" Value="Collapsed"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsHighlighted" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 위험 항목(New-WtMenuItem -Danger): 글자는 위험 단추(Btn.Danger)와 같은 빨강. 올림 · 비활성은 보통 항목 그대로 -->
  <Style x:Key="Menu.Item.Danger" TargetType="MenuItem" BasedOn="{StaticResource Home.PinMenuItem}">
    <Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/>
  </Style>
  <!-- 메뉴 항목 왼쪽 아이콘(New-WtMenuIcon). 항목이 꺼지면 아이콘도 비활성 색 -->
  <Style x:Key="Menu.Icon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Style.Triggers><Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Menu.Icon.Danger" TargetType="TextBlock" BasedOn="{StaticResource Menu.Icon}">
    <Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/>
  </Style>
  <!-- 공통 메뉴의 하위 메뉴. 보통 항목의 글꼴·상태·높이를 이어 쓰고 WPF 메뉴 키보드 동작을 유지한다. -->
  <Style x:Key="Home.PinSubmenuItem" TargetType="MenuItem" BasedOn="{StaticResource Home.PinMenuItem}">
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="MenuItem">
      <Grid>
        <Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}" CornerRadius="4">
          <DockPanel><ContentPresenter x:Name="IconSlot" DockPanel.Dock="Left" ContentSource="Icon" Margin="0,0,12,0" VerticalAlignment="Center"/>
            <TextBlock x:Name="SubmenuChevron" DockPanel.Dock="Right" Text="&#xE76C;" Margin="12,0,0,0" Style="{StaticResource T.Icon}"/>
            <ContentPresenter ContentSource="Header" VerticalAlignment="Center" RecognizesAccessKey="True"/>
          </DockPanel>
        </Border>
        <Popup x:Name="PART_Popup" Placement="Right" AllowsTransparency="True" Focusable="False" PopupAnimation="None"
               IsOpen="{Binding IsSubmenuOpen, RelativeSource={RelativeSource TemplatedParent}}">
          <Border Background="{DynamicResource B.Bg.Raised}" BorderBrush="{DynamicResource B.Border.Default}" BorderThickness="1" Padding="4" CornerRadius="8">
            <ScrollViewer MaxHeight="512" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False"><ItemsPresenter KeyboardNavigation.DirectionalNavigation="Cycle"/></ScrollViewer>
          </Border>
        </Popup>
      </Grid>
      <ControlTemplate.Triggers><Trigger Property="Icon" Value="{x:Null}"><Setter TargetName="IconSlot" Property="Visibility" Value="Collapsed"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 항목 모양은 ItemContainerStyle 대신 이 메뉴 안의 기본 모양으로 준다. ItemContainerStyle은 구분선(Separator)에도 씌우려다
       「MenuItem 모양을 Separator에 쓸 수 없음」 오류로 메뉴가 안 열린다(2026-11-07 관련 메모 줄 우클릭에서 찾음) -->
  <Style x:Key="Home.PinMenu" TargetType="ContextMenu">
    <Style.Resources>
      <Style TargetType="MenuItem" BasedOn="{StaticResource Home.PinMenuItem}"/>
      <!-- 메뉴 안의 구분선은 WPF가 MenuItem.SeparatorStyleKey 이름으로 모양을 찾는다(기본 모양은 테마 색이 아님) -->
      <Style x:Key="{x:Static MenuItem.SeparatorStyleKey}" TargetType="Separator">
        <Setter Property="Margin" Value="8,4"/><Setter Property="Focusable" Value="False"/>
        <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Separator"><Border Height="1" Background="{DynamicResource B.Border.Muted}"/></ControlTemplate></Setter.Value></Setter>
      </Style>
    </Style.Resources>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="4"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ContextMenu">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" Padding="{TemplateBinding Padding}" CornerRadius="8"><ItemsPresenter/></Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Home.TimelineEvent" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Height" Value="10"/><Setter Property="MinHeight" Value="0"/><Setter Property="Padding" Value="0"/>
    <Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid><Border Background="{TemplateBinding Background}" CornerRadius="2"/>
        <Border x:Name="Ink" Background="{DynamicResource B.Overlay.Ink}" Opacity="0" CornerRadius="2"/>
        <ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center"/>
      </Grid><ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Ink" Property="Opacity" Value="0.04"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Ink" Property="Opacity" Value="0.07"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent}"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 메모 고르기 창(New-WtModal 위): 목록 240, 두 줄 48, 이미 붙은 메모는 흐린 제목 + 「붙어 있음」으로 고를 수 없음 -->
  <DataTemplate x:Key="Memo.PickItem">
    <StackPanel>
      <DockPanel>
        <TextBlock DockPanel.Dock="Right" Text="붙어 있음" Visibility="{Binding LinkedShown}" Style="{DynamicResource T.CaptionMuted}" Margin="8,0,0,0" VerticalAlignment="Center"/>
        <TextBlock x:Name="PickTitle" Text="{Binding Title}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
      </DockPanel>
      <TextBlock Text="{Binding Sub}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
    </StackPanel>
    <DataTemplate.Triggers><DataTrigger Binding="{Binding Linked}" Value="True"><Setter TargetName="PickTitle" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></DataTrigger></DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Memo.PickRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row.TwoLine}">
    <Setter Property="IsEnabled" Value="{Binding Selectable}"/>
    <Style.Triggers><Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="Cursor" Value="Arrow"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Memo.PickList" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="VirtualizingPanel.ScrollUnit" Value="Pixel"/>
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.PickItem}"/>
    <Setter Property="ItemContainerStyle" Value="{StaticResource Memo.PickRow}"/>
    <Setter Property="Height" Value="240"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
  </Style>
  <!-- 여럿 중 하나 고르기 창(Read-WtListChoice, New-WtModal 위): 메모 고르기와 같은 두 줄 목록. 줄 수만큼만 높고 240을 넘으면 안에서 스크롤 -->
  <Style x:Key="Pick.List" TargetType="ListBox" BasedOn="{StaticResource Memo.PickList}"><Setter Property="Height" Value="NaN"/><Setter Property="MaxHeight" Value="240"/></Style>
  <!-- 편집 모달 창(New-WtEditModal, 디자인 7절 「편집 모달 창」): 제목 줄 32 + 흰 카드(좌우 8) + 아래 줄 48(왼쪽 16 상태 글 · 오른쪽 8 단추) -->
  <Style x:Key="EditModal.Body" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Margin" Value="8,0,8,0"/></Style>
  <Style x:Key="EditModal.Bar" TargetType="DockPanel"><Setter Property="Height" Value="48"/><Setter Property="Margin" Value="16,0,8,0"/></Style>
  <Style x:Key="EditModal.Status" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="Margin" Value="0,0,12,0"/>
  </Style>
  <Style x:Key="EditModal.Status.Error" TargetType="TextBlock" BasedOn="{StaticResource EditModal.Status}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <!-- 대화상자(New-WtModal, 디자인 7절): 앱 창과 같은 32 제목 줄(표식 · 제목 · 닫기) + 흰 본문 + 바깥 선 1. 틀은 창의 템플릿에 두어 창의 Content는 본문 그대로다 -->
  <Style x:Key="Modal.Window" TargetType="Window">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="UseLayoutRounding" Value="True"/><Setter Property="SnapsToDevicePixels" Value="True"/><Setter Property="TextOptions.TextFormattingMode" Value="Ideal"/>
    <Setter Property="WindowChrome.WindowChrome"><Setter.Value><WindowChrome CaptionHeight="32" ResizeBorderThickness="0" GlassFrameThickness="0" CornerRadius="0" UseAeroCaptionButtons="False"/></Setter.Value></Setter>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Window">
      <AdornerDecorator><Grid Background="{TemplateBinding Background}">
        <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
        <DockPanel Height="{DynamicResource F.Chrome.Height}" Background="{DynamicResource B.Bg.Canvas}">
          <Button x:Name="CloseButton" DockPanel.Dock="Right" Style="{DynamicResource Btn.Close}" WindowChrome.IsHitTestVisibleInChrome="True" IsTabStop="False" ToolTip="닫기 (Esc)" AutomationProperties.Name="창 닫기">
            <TextBlock Text="&#xE8BB;" Style="{DynamicResource T.Icon}" FontSize="10"/>
          </Button>
          <StackPanel Orientation="Horizontal">
            <Border Style="{DynamicResource Shell.Brand}"><TextBlock Text="W" Style="{DynamicResource Shell.BrandLetter}"/></Border>
            <TextBlock x:Name="TitleText" Text="{TemplateBinding Title}" Style="{DynamicResource T.Sub}" Margin="8,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap"/>
          </StackPanel>
        </DockPanel>
        <ContentPresenter Grid.Row="1"/>
        <Border x:Name="WindowBorder" Grid.RowSpan="2" BorderBrush="{DynamicResource B.Border.Default}" BorderThickness="1" IsHitTestVisible="False"/>
      </Grid></AdornerDecorator>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Notice.Frame" TargetType="Border"><Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="BorderThickness" Value="1"/></Style>
  <!-- 맨 위 강조 띠 3: 흰 창 위에 떠도 알람 창의 윤곽이 보이게 한다. 바깥 선까지 덮어 창 폭을 다 쓴다 -->
  <Style x:Key="Notice.Band" TargetType="Border"><Setter Property="Height" Value="3"/><Setter Property="Margin" Value="-1,-1,-1,0"/><Setter Property="Background" Value="{DynamicResource B.Accent}"/></Style>
  <Style x:Key="Notice.Head" TargetType="DockPanel"><Setter Property="Height" Value="32"/><Setter Property="Margin" Value="15,0,7,0"/></Style>
  <Style x:Key="Notice.HeadIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="Foreground" Value="{DynamicResource B.Accent}"/></Style>
  <Style x:Key="Notice.HeadText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Notice.HeadButton" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="4,0,0,0"/></Style>
  <Style x:Key="Notice.Body" TargetType="Button">
    <Setter Property="Background" Value="Transparent"/><Setter Property="Margin" Value="7,0,7,0"/><Setter Property="Padding" Value="8,4"/>
    <Setter Property="Cursor" Value="Hand"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Notice.Title" TargetType="TextBlock" BasedOn="{StaticResource T.Dialog}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Notice.Detail" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="0,4,0,0"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Notice.Buttons" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="Margin" Value="0,12,15,15"/></Style>
  <Style x:Key="Notice.Button" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <!-- 빠른 적기 창(New-WtCaptureWindow, 디자인 7절 「빠른 적기 창」): 창 바탕 위 흰 카드(좌우 · 아래 8, 모서리 8) 하나.
       카드 안은 부르는 탭이 채운다: 탭 줄(메모 탭 줄 모양 Memo.TabBar · Memo.Tab) + 글 칸. 본문 글은 메모 본문 단계(F.Memo.Body), 글 안쪽 위 12 · 좌우 16.
       탭 줄 오른쪽: 새 탭 단추(탭과 사이 4) … 상태 글(최소 폭 56, 오른쪽 맞춤) · 사이 4 · 아이콘 단추 28 -->
  <!-- 빈 본문의 예시 글자: 본문 글자 자리(안쪽 16 + 편집 칸 글자 여백 2, 위 12)에 겹친다 -->
  <!-- 설정 → 휴무일: 해 이동 줄과 간단한 표(폭 720, 머리 32 · 행 32, 셀 좌우 12, 행 사이 선 B.Border.Muted). 행은 우클릭 · Delete · F2 -->
  <Style x:Key="T.Error" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <Style x:Key="Table.Simple" TargetType="StackPanel"><Setter Property="Margin" Value="8,0,8,16"/></Style>
  <Style x:Key="Table.Head" TargetType="Border"><Setter Property="Height" Value="32"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="0,0,0,1"/></Style>
  <Style x:Key="Table.HeadText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="12,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Table.Row" TargetType="Border"><Setter Property="MinHeight" Value="32"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="Focusable" Value="True"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Table.Cell" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Margin" Value="12,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Table.CellSub" TargetType="TextBlock" BasedOn="{StaticResource Table.Cell}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="LineHeight" Value="{DynamicResource F.Caption.LineHeight}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/></Style>
  <!-- 여러 줄일 수 있는 글은 첫 줄만 보인다 -->
  <Style x:Key="Table.Note" TargetType="TextBlock" BasedOn="{StaticResource Table.CellSub}"><Setter Property="MaxHeight" Value="{DynamicResource F.Caption.LineHeight}"/></Style>
  <!-- 여러 이름을 줄여 쓴 칸(박민수 외 1): 말풍선은 글이 잘렸거나 줄인 이름이 있을 때 연다 -->
  <Style x:Key="Table.Names" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="12,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Table.Empty" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="12,12,0,0"/></Style>
  <Style x:Key="Schedule.ViewTab" TargetType="RadioButton">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Background" Value="Transparent"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/><Setter Property="MinWidth" Value="28"/><Setter Property="Padding" Value="0"/><Setter Property="Margin" Value="4,0,0,0"/>
    <Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
      <Grid>
        <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <Border x:Name="Line" Height="2" Margin="8,0" VerticalAlignment="Bottom" Background="{DynamicResource B.Accent}" Visibility="Collapsed"/>
      </Grid>
      <ControlTemplate.Triggers><Trigger Property="IsChecked" Value="True"><Setter TargetName="Line" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Schedule.ViewTabText" TargetType="RadioButton" BasedOn="{StaticResource Schedule.ViewTab}"><Setter Property="Padding" Value="12,0"/><Setter Property="Margin" Value="0"/></Style>
  <!-- 상세 · 도면 화면의 틀(디자인 README 8절 「인프라 모듈」): 고정 머리 72 + 본문 카드 한 장. 도면은 머리 위에 탭 줄 40이 붙는다 -->
  <Style x:Key="Page.Head" TargetType="Border" BasedOn="{StaticResource Card}"><Setter Property="Padding" Value="20,12,16,12"/><Setter Property="MinHeight" Value="72"/></Style>
  <Style x:Key="Page.HeadJoined" TargetType="Border" BasedOn="{StaticResource Page.Head}"><Setter Property="CornerRadius" Value="0,0,8,8"/></Style>
  <Style x:Key="Page.TabStrip" TargetType="Border" BasedOn="{StaticResource Card}"><Setter Property="Padding" Value="8,0,16,0"/><Setter Property="MinHeight" Value="40"/><Setter Property="CornerRadius" Value="8,8,0,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/></Style>
  <Style x:Key="Page.Tab" TargetType="RadioButton" BasedOn="{StaticResource Schedule.ViewTabText}"/>
  <Style x:Key="Page.Sheet" TargetType="Border" BasedOn="{StaticResource Card}"><Setter Property="Padding" Value="0"/><Setter Property="Margin" Value="0,8,0,0"/></Style>
  <!-- 본문 안쪽: 오른쪽 12는 스크롤 막대 자리다. 막대가 보이면 그만큼 줄여 글 폭이 바뀌지 않는다 -->
  <Style x:Key="Page.Body" TargetType="StackPanel"><Setter Property="Margin" Value="8,0,12,0"/>
    <Style.Triggers><DataTrigger Binding="{Binding ComputedVerticalScrollBarVisibility, RelativeSource={RelativeSource AncestorType=ScrollViewer}}" Value="Visible"><Setter Property="Margin" Value="8,0,0,0"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Page.Section" TargetType="Border"><Setter Property="Padding" Value="0,12,0,16"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <Style x:Key="Page.SectionFirst" TargetType="Border" BasedOn="{StaticResource Page.Section}"><Setter Property="BorderThickness" Value="0"/></Style>
  <Style x:Key="Page.SectionHead" TargetType="DockPanel"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Margin" Value="12,0,0,0"/></Style>
  <!-- 경로 줄: 넓은 쪽부터 센터 › 랙 › 위치. 누르면 그 화면으로 간다 -->
  <Style x:Key="Crumb" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="MinHeight" Value="16"/><Setter Property="Padding" Value="4,0"/><Setter Property="Margin" Value="-4,0"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Crumb.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Crumb.Sep" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="8"/><Setter Property="Margin" Value="8,0"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Style>
  <!-- 요약 줄: 상세 화면 맨 위 3~4칸. 첫 칸만 왼쪽 선이 없다 -->
  <Style x:Key="Fact.Cell" TargetType="Border"><Setter Property="Padding" Value="16,0,12,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="1,0,0,0"/></Style>
  <Style x:Key="Fact.CellFirst" TargetType="Border" BasedOn="{StaticResource Fact.Cell}"><Setter Property="Padding" Value="12,0"/><Setter Property="BorderThickness" Value="0"/></Style>
  <Style x:Key="Fact.Value" TargetType="TextBlock" BasedOn="{StaticResource T.Dialog}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <!-- 한도 대비 막대: 숫자와 늘 같이 쓴다 -->
  <Style x:Key="Meter" TargetType="ProgressBar"><Setter Property="Height" Value="4"/><Setter Property="Minimum" Value="0"/><Setter Property="Maximum" Value="100"/><Setter Property="Focusable" Value="False"/><Setter Property="Foreground" Value="{DynamicResource B.Accent}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ProgressBar"><Grid><Border x:Name="PART_Track" Background="{TemplateBinding Background}" CornerRadius="2"/><Border x:Name="PART_Indicator" HorizontalAlignment="Left" Background="{TemplateBinding Foreground}" CornerRadius="2"/></Grid></ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 표 안의 묶음 머리(접지 않음)와 링크. 링크는 글자가 칸 글자와 같은 x에서 시작하고 넘치면 말줄임이다 -->
  <Style x:Key="Table.GroupHead" TargetType="Border"><Setter Property="MinHeight" Value="32"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/></Style>
  <Style x:Key="Table.Link" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="MinHeight" Value="24"/><Setter Property="Padding" Value="4,0"/><Setter Property="Margin" Value="-4,0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><TextBlock Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/></Border></ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 찾아 고르는 칸의 단추: 고르기 칸(Combo)과 같은 테두리 · 여백 · 화살표 -->
  <Style x:Key="Combo.Button" TargetType="Button">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/><Setter Property="BorderThickness" Value="1"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="Padding" Value="10,0,32,0"/>
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/><Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid>
        <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}"/>
        <ContentPresenter Margin="{TemplateBinding Padding}" HorizontalAlignment="Left" VerticalAlignment="Center" RecognizesAccessKey="False"/>
        <TextBlock Text="&#xE70D;" FontFamily="{DynamicResource Font.Icon}" FontSize="12" Foreground="{DynamicResource B.Text.Secondary}" HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,12,0"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>

  <!-- 오른쪽 카드: 확인 · 단계를 오가는 나눔 버튼(높이 28), 확인 묶음, 목차. 칸 안이 글자 + 개수라 글자 틀(Seg.Text)은 쓰지 않는다 -->
  <Style x:Key="Page.Switch" TargetType="Border" BasedOn="{StaticResource Seg.Box}"><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/></Style>
  <Style x:Key="Page.SwitchItem" TargetType="RadioButton" BasedOn="{StaticResource Seg}"><Setter Property="MinHeight" Value="24"/></Style>
  <PopupAnimation x:Key="{x:Static SystemParameters.MenuPopupAnimationKey}">None</PopupAnimation>
  <PopupAnimation x:Key="{x:Static SystemParameters.ToolTipPopupAnimationKey}">None</PopupAnimation>
  <Style x:Key="ToolTip" TargetType="ToolTip">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Padding" Value="8,6"/>
    <Setter Property="MaxWidth" Value="{DynamicResource F.ToolTip.MaxWidth}"/>
    <Setter Property="HasDropShadow" Value="False"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToolTip">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
        <ContentPresenter TextBlock.LineHeight="{DynamicResource F.Caption.LineHeight}">
          <ContentPresenter.Resources><Style TargetType="TextBlock"><Setter Property="TextWrapping" Value="Wrap"/></Style></ContentPresenter.Resources>
        </ContentPresenter>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style TargetType="ToolTip" BasedOn="{StaticResource ToolTip}"/>
</ResourceDictionary>
'@
    Calendar = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">
  <!-- 일정 2판: 월 달력·사이드바·편집 폼. 값은 7·8절과 U4/U13. -->
  <!-- 근태 표·폼: 디자인 2판 U14. 탭은 값 대신 이 쓰임새 스타일을 쓴다. -->
  <Style x:Key="Attendance.Page" TargetType="Grid"/>
  <Style x:Key="Attendance.Header" TargetType="DockPanel" BasedOn="{StaticResource Card.Head}"/>
  <Style x:Key="Attendance.TableHost" TargetType="Grid"><Setter Property="Margin" Value="16,0,16,16"/></Style>
  <Style x:Key="Attendance.Action" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="Height" Value="32"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Attendance.Action.Primary" TargetType="Button" BasedOn="{StaticResource Btn.Primary}"><Setter Property="Height" Value="32"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Attendance.ClockPlace" TargetType="ComboBox" BasedOn="{StaticResource Combo}"><Setter Property="Width" Value="112"/><Setter Property="Height" Value="32"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="ToolTipService.ShowOnDisabled" Value="True"/></Style>
  <Style x:Key="Attendance.PlaceInput" TargetType="TextBox" BasedOn="{StaticResource Input}"><Setter Property="Width" Value="160"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <Style x:Key="Attendance.PlaceChip" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Setter Property="MinHeight" Value="28"/>
    <Setter Property="Padding" Value="8,0,2,0"/>
    <Setter Property="Margin" Value="0,2,4,2"/>
  </Style>
  <Style x:Key="Attendance.PlaceChipText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="TextWrapping" Value="NoWrap"/>
    <Setter Property="Margin" Value="0,0,4,0"/>
  </Style>
  <Style x:Key="Attendance.PlaceChipRemove" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="24"/>
    <Setter Property="Height" Value="24"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/>
    <Setter Property="FontSize" Value="10"/>
    <Setter Property="Content" Value="&#xE711;"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Attendance.Month" TargetType="TextBlock" BasedOn="{StaticResource T.Title}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="4,0"/></Style>
  <Style x:Key="Attendance.Body" TargetType="DockPanel"><Setter Property="Margin" Value="16,0,16,16"/></Style>
  <Style x:Key="Attendance.Field" TargetType="StackPanel"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Attendance.Label" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="0,0,0,8"/></Style>
  <Style x:Key="Attendance.Error" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter Property="Margin" Value="0,4,0,0"/></Style>
  <Style x:Key="Attendance.SummaryRow" TargetType="DockPanel"><Setter Property="MinHeight" Value="32"/></Style>
  <Style x:Key="Attendance.SummaryChild" TargetType="DockPanel" BasedOn="{StaticResource Attendance.SummaryRow}"><Setter Property="Margin" Value="12,0,0,0"/></Style>
  <!-- 이번 달 요약과 아래 대휴(전체 기간) 사이: 위아래 8 + 선 1 -->
  <Style x:Key="Attendance.SummaryDivider" TargetType="Border"><Setter Property="Height" Value="1"/><Setter Property="Margin" Value="0,8"/><Setter Property="Background" Value="{DynamicResource B.Border.Muted}"/></Style>
  <Style x:Key="Attendance.Note" TargetType="TextBox" BasedOn="{StaticResource Input}"><Setter Property="AcceptsReturn" Value="True"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/></Style>
  <Style x:Key="Attendance.CellText" TargetType="TextBlock" BasedOn="{StaticResource Task.Text}"/>
  <Style x:Key="Attendance.Number" TargetType="TextBlock" BasedOn="{StaticResource Attendance.CellText}"><Setter Property="TextAlignment" Value="Right"/></Style>
  <Style x:Key="Attendance.NoteCell" TargetType="DataGridCell" BasedOn="{StaticResource Task.Cell}"><Setter Property="Padding" Value="0,0,12,0"/></Style>
  <Style x:Key="Attendance.NoteHead" TargetType="DataGridColumnHeader" BasedOn="{StaticResource Task.Header}"><Setter Property="Padding" Value="0,0,12,0"/></Style>
  <!-- 종류 칸: 휴가 · 업무외만 작은 배지(높이 20 · 좌우 6 · 모서리 4 · F.Caption). 근무 · 출장 · 기타는 보통 글자. 배지를 왼쪽으로 6 당겨 글 시작이 줄마다 같다 -->
  <Style x:Key="Attendance.KindBadge" TargetType="Border">
    <Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="MinHeight" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Setter Property="Padding" Value="6,0"/><Setter Property="Margin" Value="-6,0"/><Setter Property="Background" Value="Transparent"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding KindGroup}" Value="leave"><Setter Property="Background" Value="{DynamicResource B.Cal.Leave.Bg}"/></DataTrigger>
      <DataTrigger Binding="{Binding KindGroup}" Value="overtime"><Setter Property="Background" Value="{DynamicResource B.Cal.Overtime.Bg}"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Attendance.KindText" TargetType="TextBlock" BasedOn="{StaticResource Attendance.CellText}">
    <Style.Triggers>
      <DataTrigger Binding="{Binding KindGroup}" Value="leave"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="LineHeight" Value="{DynamicResource F.Caption.LineHeight}"/><Setter Property="Foreground" Value="{DynamicResource B.Cal.Leave.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding KindGroup}" Value="overtime"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="LineHeight" Value="{DynamicResource F.Caption.LineHeight}"/><Setter Property="Foreground" Value="{DynamicResource B.Cal.Overtime.Text}"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Attendance.KindCell" TargetType="DataGridCell" BasedOn="{StaticResource Task.Cell}"><Setter Property="AutomationProperties.Name" Value="{Binding Kind}"/></Style>
  <DataTemplate x:Key="Attendance.KindItem"><Border Style="{StaticResource Attendance.KindBadge}"><TextBlock Text="{Binding Kind}" Style="{StaticResource Attendance.KindText}"/></Border></DataTemplate>
  <Style x:Key="Attendance.Row" TargetType="DataGridRow">
    <Setter Property="AutomationProperties.Name" Value="{Binding Note}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="DataGridRow">
      <Border Background="{TemplateBinding Background}"><Grid>
        <DataGridCellsPresenter/>
        <Border x:Name="SelectionMark" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed" IsHitTestVisible="False"/>
      </Grid></Border>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="SelectionMark" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>

    <Setter Property="MinHeight" Value="32"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderThickness" Value="0"/><Setter Property="ToolTip" Value="{Binding Problem}"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding Problem}" Value=""><Setter Property="ToolTip" Value="{x:Null}"/></DataTrigger>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Attendance.Table" TargetType="DataGrid">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="BorderThickness" Value="0"/><Setter Property="HorizontalGridLinesBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="GridLinesVisibility" Value="Horizontal"/><Setter Property="HeadersVisibility" Value="Column"/>
    <Setter Property="RowStyle" Value="{StaticResource Attendance.Row}"/><Setter Property="CellStyle" Value="{StaticResource Task.Cell}"/><Setter Property="ColumnHeaderStyle" Value="{StaticResource Task.Header}"/>
    <Setter Property="RowHeight" Value="32"/><Setter Property="ColumnHeaderHeight" Value="32"/>
  </Style>
  <DataTemplate x:Key="Attendance.TableView">
    <DataGrid Style="{DynamicResource Attendance.Table}" AutoGenerateColumns="False" IsReadOnly="True" CanUserAddRows="False" CanUserDeleteRows="False" CanUserReorderColumns="False" CanUserResizeRows="False" CanUserSortColumns="False" SelectionMode="Single" SelectionUnit="FullRow" AutomationProperties.Name="근태 기록">
      <DataGrid.Columns>
        <DataGridTextColumn Header="날짜" Binding="{Binding Date}" Width="112" ElementStyle="{StaticResource Attendance.CellText}"/>
        <DataGridTemplateColumn Header="종류" Width="88" ClipboardContentBinding="{Binding Kind}" CellTemplate="{StaticResource Attendance.KindItem}" CellStyle="{StaticResource Attendance.KindCell}"/>
        <DataGridTextColumn Header="시작" Binding="{Binding Start}" Width="64" ElementStyle="{StaticResource Attendance.CellText}"/>
        <DataGridTextColumn Header="끝" Binding="{Binding End}" Width="64" ElementStyle="{StaticResource Attendance.CellText}"/>
        <DataGridTextColumn Header="장소" Binding="{Binding Place}" Width="104" ElementStyle="{StaticResource Attendance.CellText}"/>
        <DataGridTextColumn Header="이동" Binding="{Binding Travel}" Width="56" HeaderStyle="{StaticResource Task.HeaderRight}" ElementStyle="{StaticResource Attendance.Number}"/>
        <DataGridTextColumn Header="시간" Binding="{Binding Duration}" Width="64" HeaderStyle="{StaticResource Task.HeaderRight}" ElementStyle="{StaticResource Attendance.Number}"/>
        <DataGridTextColumn Header="메모" Binding="{Binding Note}" Width="*" CellStyle="{StaticResource Attendance.NoteCell}" HeaderStyle="{StaticResource Attendance.NoteHead}" ElementStyle="{StaticResource Attendance.CellText}"/>
      </DataGrid.Columns>
    </DataGrid>
  </DataTemplate>
  <Style x:Key="Schedule.Page" TargetType="Grid"/>
  <Style x:Key="Schedule.Header" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="24,0,16,0"/></Style>
  <Style x:Key="Schedule.Body" TargetType="DockPanel"><Setter Property="Margin" Value="16,0,16,16"/></Style>
  <Style x:Key="Schedule.Month" TargetType="TextBlock" BasedOn="{StaticResource T.Title}"><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.MonthMove" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.Weekday" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Height" Value="28"/><Setter Property="Padding" Value="8,6,0,0"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Style>
  <Style x:Key="Schedule.Day" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Padding" Value="0"/><Setter Property="MinHeight" Value="88"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,1,1"/>
    <Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="VerticalContentAlignment" Value="Top"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Grid>
      <Border Background="{TemplateBinding Background}" BorderBrush="{DynamicResource B.Border.Muted}" BorderThickness="{TemplateBinding BorderThickness}"/>
      <ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Top"/>
      <Border x:Name="Selection" BorderBrush="{DynamicResource B.Accent}" BorderThickness="1" Visibility="Collapsed" IsHitTestVisible="False"/>
    </Grid><ControlTemplate.Triggers><Trigger Property="Tag" Value="Selected"><Setter TargetName="Selection" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Schedule.DayOff" TargetType="Button" BasedOn="{StaticResource Schedule.Day}"><Setter Property="Background" Value="{DynamicResource B.Cal.DayOff}"/></Style>
  <Style x:Key="Schedule.Today" TargetType="Button" BasedOn="{StaticResource Schedule.Day}"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Style>
  <Style x:Key="Schedule.DayHead" TargetType="Grid"><Setter Property="Height" Value="30"/></Style>
  <Style x:Key="Schedule.DateCircle" TargetType="Border"><Setter Property="Width" Value="24"/><Setter Property="Height" Value="24"/><Setter Property="CornerRadius" Value="12"/><Setter Property="Margin" Value="4,6,0,0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Schedule.Date" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/></Style>

  <Style x:Key="Schedule.Holiday" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter Property="Margin" Value="34,10,4,0"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Schedule.Chip" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="2"/><Setter Property="Margin" Value="4,0,4,2"/><Setter Property="Padding" Value="4,0"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/></Style>
  <Style x:Key="Schedule.ChipText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Schedule.More" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="8,0,4,0"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Schedule.Side" TargetType="Grid"/>
  <Style x:Key="Schedule.Add" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.SideBody" TargetType="DockPanel" BasedOn="{StaticResource Schedule.Body}"/>
  <Style x:Key="Schedule.Form" TargetType="StackPanel"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <!-- 편집 폼 단추 줄(삭제 · 저장 · 취소): 칸 스크롤 밖 아래에 고정하고 스크롤 영역과 사이 12. 펼친 칸이 단추 바로 뒤에서 잘려 겹쳐 보이지 않게(디자인 8절 일정) -->
  <Style x:Key="Schedule.FormButtons" TargetType="DockPanel"><Setter Property="Margin" Value="0,12,0,0"/></Style>
  <Style x:Key="Schedule.Field" TargetType="StackPanel"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Schedule.FieldLabel" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="0,0,0,8"/></Style>
  <Style x:Key="Schedule.RangeDash" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="8,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.Error" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter Property="Margin" Value="0,4,0,0"/></Style>
  <Style x:Key="Schedule.Separator" TargetType="Border"><Setter Property="Height" Value="16"/></Style>
  <!-- 알람 자세히(디자인 8절 일정): 알람 칸 아래 4의 접힌 줄 28 · 바탕 없음 · Surface 조작색 · 모서리 4, 펼치면 아래 8부터 칸 넷 -->
  <Style x:Key="Schedule.AlarmMore" TargetType="Button">
    <Setter Property="Background" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Margin" Value="0,4,0,0"/>
    <Setter Property="Padding" Value="4,0,8,0"/><Setter Property="HorizontalAlignment" Value="Stretch"/><Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/><Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Schedule.AlarmMoreIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="10"/><Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"/></Style>
  <Style x:Key="Schedule.AlarmMoreText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"/></Style>
  <Style x:Key="Schedule.AlarmMoreSummary" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Schedule.AlarmMorePanel" TargetType="StackPanel"><Setter Property="Margin" Value="0,8,0,0"/></Style>
  <Style x:Key="Schedule.EventRow" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Height" Value="Auto"/><Setter Property="MinHeight" Value="32"/><Setter Property="Padding" Value="0"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Schedule.EventTime" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Width" Value="64"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Margin" Value="0,2,0,0"/></Style>
  <Style x:Key="Schedule.EventTitle" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 일정 2단계 관련 메모(디자인 README 「일정」): 폼 맨 아래 머리 · 줄 32 · 단추 줄, 일정 · 루틴 줄 끝 개수 -->
  <Style x:Key="Schedule.LinkSection" TargetType="StackPanel"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Schedule.LinkHead" TargetType="TextBlock" BasedOn="{StaticResource Schedule.FieldLabel}"/>
  <!-- 모달을 닫으면 포커스가 누른 줄로 돌아온다. 줄이 폼 폭을 다 써서 바깥 포커스 선은 좌우가 잘리므로 안쪽에 그린다 -->
  <Style x:Key="Schedule.LinkRow" TargetType="Button" BasedOn="{StaticResource Schedule.EventRow}"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/></Style>
  <Style x:Key="Schedule.LinkBody" TargetType="DockPanel"><Setter Property="Margin" Value="8,0"/></Style>
  <Style x:Key="Schedule.LinkIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="0,0,8,0"/></Style>
  <Style x:Key="Schedule.LinkTitle" TargetType="TextBlock" BasedOn="{StaticResource Schedule.EventTitle}"/>
  <Style x:Key="Schedule.LinkScope" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Schedule.LinkButtons" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="Margin" Value="0,8,0,0"/></Style>
  <Style x:Key="Schedule.LinkChevron" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="10"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <!-- 일정 · 루틴 줄 끝 관련 메모 단추(누르면 그 메모를 모달로): 높이 24 · 안쪽 좌우 6 · 모서리 4 · 바탕 없음(Surface 조작색), 아이콘 12 + 간격 4 + 숫자.
       왼쪽 여백 2 + 안쪽 6 = 제목과 아이콘 사이 8 -->
  <Style x:Key="Schedule.LinkCount" TargetType="Button">
    <Setter Property="Background" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Setter Property="Height" Value="24"/><Setter Property="Padding" Value="6,0"/><Setter Property="Margin" Value="2,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Schedule.LinkCountIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"/><Setter Property="Margin" Value="0,0,4,0"/></Style>
  <Style x:Key="Schedule.LinkCountText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 표 · 루틴 보기 줄 안의 같은 단추: 줄의 키(Enter · Space)가 줄 것이라 Tab으로는 서지 않는다 -->
  <Style x:Key="Schedule.TableLink" TargetType="Button" BasedOn="{StaticResource Schedule.LinkCount}"><Setter Property="Focusable" Value="False"/></Style>
  <!-- 루틴 폼 요일 단추(디자인 8절 일정): 7칸 한 줄 · 높이 32 · 사이 4 · 모서리 4. 안 고른 날은 Btn 모양, 고른 날은 B.Accent 채움 + B.OnAccent 굵게 -->
  <Style x:Key="Schedule.DayRow" TargetType="UniformGrid"><Setter Property="Columns" Value="7"/><Setter Property="Rows" Value="1"/><Setter Property="Margin" Value="-2,0"/></Style>
  <Style x:Key="Schedule.DayToggle" TargetType="ToggleButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="FontWeight" Value="{DynamicResource F.Body.Weight}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Control}"/><Setter Property="Padding" Value="0"/><Setter Property="Margin" Value="2,0"/>
    <Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}">
        <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsChecked" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
        <Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
      </Trigger>
      <MultiTrigger><MultiTrigger.Conditions><Condition Property="IsChecked" Value="True"/><Condition Property="IsMouseOver" Value="True"/></MultiTrigger.Conditions>
        <Setter Property="Background" Value="{DynamicResource B.Accent.Hover}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent.Hover}"/></MultiTrigger>
      <MultiTrigger><MultiTrigger.Conditions><Condition Property="IsChecked" Value="True"/><Condition Property="IsPressed" Value="True"/></MultiTrigger.Conditions>
        <Setter Property="Background" Value="{DynamicResource B.Accent.Pressed}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent.Pressed}"/></MultiTrigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Holiday.Bar" TargetType="DockPanel"><Setter Property="Margin" Value="14,10,20,10"/></Style>
  <Style x:Key="Holiday.Year" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="4,0"/></Style>
  <!-- 해 · 달 고르기 (달력 머리줄의 해 · 달 단추 아래 펼침 면): 떠 있는 면 + 위 줄 ‹ 2026년 › + 4 × 3 달 칸 60 × 44 -->
  <Style x:Key="Picker.Panel" TargetType="Border"><Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Overlay}"/><Setter Property="Padding" Value="10,8,10,10"/></Style>
  <Style x:Key="Picker.Head" TargetType="DockPanel"><Setter Property="Height" Value="36"/><Setter Property="Margin" Value="0,0,0,4"/></Style>
  <Style x:Key="Picker.Year" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Picker.Month" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Width" Value="60"/><Setter Property="Height" Value="44"/><Setter Property="Margin" Value="2"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/></Style>
  <Style x:Key="Picker.Today" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Margin" Value="0,4,0,0"/></Style>
  <Style x:Key="Picker.MonthSelected" TargetType="Button" BasedOn="{StaticResource Picker.Month}"><Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent.Hover}"/></Trigger><Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent.Pressed}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 달력 머리줄: 「2026년 11월 ⌄」 단추(글자 자리는 예전 제목과 같게 왼쪽 -8), ‹ 오늘 › 묶음 -->
  <Style x:Key="Schedule.MonthButton" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Width" Value="Auto"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="-8,0,0,0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></Style>
  <Style x:Key="Schedule.MonthChevron" TargetType="TextBlock"><Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/><Setter Property="FontSize" Value="12"/><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/></Style>
  <!-- 일정 줄: 체크 상자 + [시각 칸 64 · 제목 (+ 여러 날이면 둘째 줄 기간)]. 한 줄 32 · 두 줄 48 -->
  <Style x:Key="Schedule.EventBody" TargetType="DockPanel"><Setter Property="Margin" Value="0,6,0,6"/></Style>
  <Style x:Key="Schedule.EventSub" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Schedule.EventCheck" TargetType="CheckBox" BasedOn="{StaticResource Check}"><Setter Property="Margin" Value="0,2,10,0"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Background" Value="Transparent"/></Style>
  <!-- 달력 칸: 끝낸 일정 칩 앞의 체크 표시(CheckMark E73E 10), 여러 날 막대(흰 바탕 + 1 B.Border.Default, 주를 넘는 쪽은 열어 둠) -->
  <Style x:Key="Schedule.ChipMark" TargetType="Run"><Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/><Setter Property="FontSize" Value="10"/></Style>
  <Style x:Key="Schedule.BarLanes" TargetType="StackPanel"><Setter Property="Margin" Value="0,30,0,0"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Schedule.BarLane" TargetType="Grid"><Setter Property="Height" Value="20"/><Setter Property="Margin" Value="0,0,0,2"/></Style>
  <Style x:Key="Schedule.Bar" TargetType="Border"><Setter Property="Cursor" Value="Hand"/><Setter Property="Height" Value="20"/><Setter Property="Margin" Value="4,0,4,0"/><Setter Property="Padding" Value="3,0"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="2"/></Style>
  <Style x:Key="Schedule.BarFromPrev" TargetType="Border" BasedOn="{StaticResource Schedule.Bar}"><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="Padding" Value="4,0,3,0"/><Setter Property="BorderThickness" Value="0,1,1,1"/><Setter Property="CornerRadius" Value="0,2,2,0"/></Style>
  <Style x:Key="Schedule.BarToNext" TargetType="Border" BasedOn="{StaticResource Schedule.Bar}"><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="BorderThickness" Value="1,1,0,1"/><Setter Property="CornerRadius" Value="2,0,0,2"/></Style>
  <Style x:Key="Schedule.BarMiddle" TargetType="Border" BasedOn="{StaticResource Schedule.Bar}"><Setter Property="Margin" Value="0"/><Setter Property="Padding" Value="4,0,0,0"/><Setter Property="BorderThickness" Value="0,1,0,1"/><Setter Property="CornerRadius" Value="0"/></Style>
  <Style x:Key="Schedule.RoutineCount" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 일정 3단계(디자인 README 「일정」): 머리줄 제목 · ‹ 오늘 › · 찾기 · 깔때기 · 보기 전환(메모 탭 모양), 표 · 할 일 줄, 루틴 보기 -->
  <Style x:Key="Schedule.ViewTitle" TargetType="TextBlock" BasedOn="{StaticResource T.Title}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Schedule.TableNav" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="Margin" Value="12,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.TodayButton" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/><Setter Property="MinHeight" Value="0"/><Setter Property="Margin" Value="4,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.Search" TargetType="Grid"><Setter Property="Width" Value="200"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.Filter" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="4,0,8,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.ViewTabIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="Width" Value="28"/><Setter Property="TextAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.TableHead" TargetType="Border" BasedOn="{StaticResource Table.Head}"/>
  <Style x:Key="Schedule.TableCheck" TargetType="CheckBox" BasedOn="{StaticResource Check}"><Setter Property="Margin" Value="12,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Schedule.TableRoutineIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="0,0,6,0"/></Style>
  <Style x:Key="Schedule.TableMeta" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <Style x:Key="Schedule.TableWarn" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Icon}"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 할 일 색(디자인 README 「일정」): 배지 = 높이 20 · 모서리 4 · F.Caption, 연한 상태 바탕 + 상태 글자. 기한 지남 = 오류 · 오늘 = 정보 · 마감 임박 = 경고 -->
  <Style x:Key="Schedule.CountBadge" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="{DynamicResource B.Status.Info.Bg}"/></Style>
  <Style x:Key="Schedule.CountBadgeText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Info.Text}"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.DueBadge" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Schedule.TagChip" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Style>
  <Style x:Key="Schedule.TagChipText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Schedule.TableRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row}"><Setter Property="Padding" Value="0"/></Style>
  <!-- 표 · 할 일 줄: 체크 40 · 날짜(Schedule.Width.Date, 화면이 120 · 176 중에서 정한다) · 시각 88 · 제목(나머지) · 태그 140 · 기한 96. IsHead면 할 일 묶음 머리(펼침 단추 · 이름 · 개수 배지) -->
  <DataTemplate x:Key="Schedule.TableItem">
    <Grid MinHeight="32">
      <Grid.ColumnDefinitions><ColumnDefinition Width="40"/><ColumnDefinition Width="{DynamicResource Schedule.Width.Date}"/><ColumnDefinition Width="88"/><ColumnDefinition Width="*"/><ColumnDefinition Width="140"/><ColumnDefinition Width="96"/></Grid.ColumnDefinitions>
      <StackPanel x:Name="Head" Grid.ColumnSpan="6" Orientation="Horizontal" Visibility="Collapsed">
        <TextBlock Text="{Binding HeadGlyph}" Style="{DynamicResource Schedule.ViewTabIcon}" FontSize="10" Margin="6,0" Foreground="{DynamicResource B.Text.Secondary}"/>
        <TextBlock Text="{Binding HeadName}" VerticalAlignment="Center" Style="{DynamicResource T.Body}" FontWeight="{DynamicResource F.BodyStrong.Weight}"/>
        <Border x:Name="HeadBadge" Style="{DynamicResource Schedule.CountBadge}"><TextBlock x:Name="HeadCount" Text="{Binding HeadCount}" Style="{DynamicResource Schedule.CountBadgeText}"/></Border>
      </StackPanel>
      <CheckBox x:Name="Check" Grid.Column="0" Style="{DynamicResource Schedule.TableCheck}" IsChecked="{Binding Done, Mode=OneWay}" IsEnabled="{Binding CanCheck}" ToolTip="{Binding CheckTip}" AutomationProperties.Name="{Binding CheckName}" ToolTipService.ShowOnDisabled="True"/>
      <TextBlock x:Name="DateCell" Grid.Column="1" Text="{Binding DateText}" Style="{DynamicResource Table.CellSub}"/>
      <TextBlock x:Name="TimeCell" Grid.Column="2" Text="{Binding TimeText}" Style="{DynamicResource Table.CellSub}"/>
      <DockPanel x:Name="TitleCell" Grid.Column="3" Margin="12,0">
        <TextBlock DockPanel.Dock="Left" Text="&#xE8EE;" Visibility="{Binding RoutineShown}" Style="{DynamicResource Schedule.TableRoutineIcon}"/>
        <Button DockPanel.Dock="Right" Tag="links" Visibility="{Binding MemoShown}" Style="{DynamicResource Schedule.TableLink}" ToolTip="{Binding MemoTip}" AutomationProperties.Name="{Binding MemoName}">
          <StackPanel Orientation="Horizontal"><TextBlock Text="&#xE70B;" Style="{DynamicResource Schedule.LinkCountIcon}"/><TextBlock Text="{Binding MemoCount}" Style="{DynamicResource Schedule.LinkCountText}"/></StackPanel>
        </Button>
        <Border x:Name="CheckBadge" DockPanel.Dock="Right" Visibility="{Binding ChecklistShown}" Style="{DynamicResource Checklist.RowBadge}" ToolTip="{Binding ChecklistTip}">
          <TextBlock x:Name="CheckBadgeText" Text="{Binding ChecklistText}" Style="{DynamicResource Checklist.RowBadgeText}"/>
        </Border>
        <TextBlock DockPanel.Dock="Right" Text="{Binding Progress}" Visibility="{Binding ProgressShown}" Style="{DynamicResource Schedule.TableMeta}"/>
        <TextBlock x:Name="TitleText" Text="{Binding Title}" Style="{DynamicResource Table.Cell}" Margin="0"/>
      </DockPanel>
      <ItemsControl x:Name="TagCell" Grid.Column="4" ItemsSource="{Binding Tags}" Margin="12,0" VerticalAlignment="Center" Focusable="False">
        <ItemsControl.ItemsPanel><ItemsPanelTemplate><StackPanel Orientation="Horizontal"/></ItemsPanelTemplate></ItemsControl.ItemsPanel>
        <ItemsControl.ItemTemplate><DataTemplate><Border Style="{DynamicResource Schedule.TagChip}"><TextBlock Text="{Binding}" Style="{DynamicResource Schedule.TagChipText}"/></Border></DataTemplate></ItemsControl.ItemTemplate>
      </ItemsControl>
      <Border x:Name="DueCell" Grid.Column="5" Margin="12,0,0,0" Style="{DynamicResource Schedule.DueBadge}">
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
          <TextBlock Text="&#xE814;" Visibility="{Binding DueWarn}" Style="{DynamicResource Schedule.TableWarn}"/>
          <TextBlock x:Name="DueText" Text="{Binding DueText}" Style="{DynamicResource Table.CellSub}" Margin="0"/>
        </StackPanel>
      </Border>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding IsHead}" Value="True">
        <Setter TargetName="Head" Property="Visibility" Value="Visible"/>
        <Setter TargetName="Check" Property="Visibility" Value="Collapsed"/><Setter TargetName="DateCell" Property="Visibility" Value="Collapsed"/><Setter TargetName="TimeCell" Property="Visibility" Value="Collapsed"/>
        <Setter TargetName="TitleCell" Property="Visibility" Value="Collapsed"/><Setter TargetName="TagCell" Property="Visibility" Value="Collapsed"/><Setter TargetName="DueCell" Property="Visibility" Value="Collapsed"/>
      </DataTrigger>
      <DataTrigger Binding="{Binding Group}" Value="overdue"><Setter TargetName="HeadBadge" Property="Background" Value="{DynamicResource B.Status.Error.Bg}"/><Setter TargetName="HeadCount" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding Group}" Value="soon"><Setter TargetName="HeadBadge" Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/><Setter TargetName="HeadCount" Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding Done}" Value="True"><Setter TargetName="TitleText" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></DataTrigger>
      <DataTrigger Binding="{Binding DueStrong}" Value="True"><Setter TargetName="DueText" Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></DataTrigger>
      <DataTrigger Binding="{Binding DueKind}" Value="over"><Setter TargetName="DueCell" Property="Background" Value="{DynamicResource B.Status.Error.Bg}"/><Setter TargetName="DueCell" Property="Padding" Value="6,0"/><Setter TargetName="DueText" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding DueKind}" Value="soon"><Setter TargetName="DueCell" Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/><Setter TargetName="DueCell" Property="Padding" Value="6,0"/><Setter TargetName="DueText" Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding ChecklistDone}" Value="True"><Setter TargetName="CheckBadge" Property="Background" Value="{DynamicResource B.Status.Success.Bg}"/><Setter TargetName="CheckBadgeText" Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Schedule.TableList" TargetType="ListBox" BasedOn="{StaticResource List}"><Setter Property="ItemContainerStyle" Value="{StaticResource Schedule.TableRow}"/><Setter Property="ItemTemplate" Value="{StaticResource Schedule.TableItem}"/></Style>
  <!-- 루틴 보기 줄: 이름(나머지) · 규칙 220 · 시각 72 · 오늘 88 · 메모 60. 오늘 88은 「오늘 없음」이 글자 크게에서도 잘리지 않는 폭 -->
  <DataTemplate x:Key="Schedule.RoutineItem">
    <Grid MinHeight="32">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="220"/><ColumnDefinition Width="72"/><ColumnDefinition Width="88"/><ColumnDefinition Width="60"/></Grid.ColumnDefinitions>
      <DockPanel Margin="12,0">
        <TextBlock DockPanel.Dock="Left" Text="&#xE8EE;" Style="{DynamicResource Schedule.TableRoutineIcon}"/>
        <Border x:Name="RoutineCheckBadge" DockPanel.Dock="Right" Visibility="{Binding ChecklistShown}" Style="{DynamicResource Checklist.RowBadge}" ToolTip="{Binding ChecklistTip}">
          <TextBlock x:Name="RoutineCheckBadgeText" Text="{Binding ChecklistText}" Style="{DynamicResource Checklist.RowBadgeText}"/>
        </Border>
        <TextBlock x:Name="RoutineName" Text="{Binding Title}" Style="{DynamicResource Table.Cell}" Margin="0"/>
      </DockPanel>
      <TextBlock Grid.Column="1" Text="{Binding RuleText}" Style="{DynamicResource Table.CellSub}"/>
      <TextBlock Grid.Column="2" Text="{Binding TimeText}" Style="{DynamicResource Table.CellSub}"/>
      <TextBlock x:Name="RoutineToday" Grid.Column="3" Text="{Binding TodayText}" Style="{DynamicResource Table.CellSub}"/>
      <Button Grid.Column="4" Tag="links" Margin="6,0" HorizontalAlignment="Left" Visibility="{Binding MemoShown}" Style="{DynamicResource Schedule.TableLink}" ToolTip="{Binding MemoTip}" AutomationProperties.Name="{Binding MemoName}">
        <StackPanel Orientation="Horizontal"><TextBlock Text="&#xE70B;" Style="{DynamicResource Schedule.LinkCountIcon}"/><TextBlock Text="{Binding MemoCount}" Style="{DynamicResource Schedule.LinkCountText}"/></StackPanel>
      </Button>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Problem}" Value="True"><Setter TargetName="RoutineName" Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></DataTrigger>
      <DataTrigger Binding="{Binding TodayStrong}" Value="True"><Setter TargetName="RoutineToday" Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></DataTrigger>
      <DataTrigger Binding="{Binding ChecklistDone}" Value="True"><Setter TargetName="RoutineCheckBadge" Property="Background" Value="{DynamicResource B.Status.Success.Bg}"/><Setter TargetName="RoutineCheckBadgeText" Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Schedule.RoutineList" TargetType="ListBox" BasedOn="{StaticResource List}"><Setter Property="ItemContainerStyle" Value="{StaticResource Schedule.TableRow}"/><Setter Property="ItemTemplate" Value="{StaticResource Schedule.RoutineItem}"/></Style>
  <!-- 날짜 고르기(New-WtDayPicker): 해 · 달 고르기와 같은 면, 작은 달력과 같은 날짜 칸 -->
  <Style x:Key="Picker.Week" TargetType="UniformGrid"><Setter Property="Columns" Value="7"/><Setter Property="Height" Value="20"/></Style>
  <Style x:Key="Picker.DayCircle" TargetType="Border"><Setter Property="Width" Value="22"/><Setter Property="Height" Value="22"/><Setter Property="CornerRadius" Value="11"/></Style>
</ResourceDictionary>
'@
    Table = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">
  <Style x:Key="Doc.TreeHead" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="16,0,8,0"/></Style>
  <Style x:Key="Doc.TreeFoot" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Margin" Value="8,8,8,8"/></Style>
  <Style x:Key="Doc.Columns" TargetType="Border"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="Padding" Value="12,0"/></Style>
  <Style x:Key="Doc.Column" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="12,0,0,0"/></Style>
  <Style x:Key="Doc.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="Tag" Value="{Binding}"/>
    <Setter Property="ToolTip" Value="{Binding Path}"/>
  </Style>
  <DataTemplate x:Key="Doc.Item">
    <DockPanel>
      <TextBlock DockPanel.Dock="Right" Text="{Binding SizeText}" Style="{DynamicResource T.Sub}" Width="80" TextAlignment="Right" Margin="12,0,0,0" VerticalAlignment="Center"/>
      <TextBlock DockPanel.Dock="Right" Text="{Binding ModifiedText}" Style="{DynamicResource T.Sub}" Width="130" Margin="12,0,0,0" VerticalAlignment="Center"/>
      <TextBlock DockPanel.Dock="Right" Text="{Binding Kind}" Style="{DynamicResource T.Sub}" Width="90" Margin="12,0,0,0" VerticalAlignment="Center"/>
      <TextBlock x:Name="DocIcon" DockPanel.Dock="Left" Text="{Binding IconText}" Style="{DynamicResource T.Icon}" Foreground="{DynamicResource B.SubText}" Width="20"/>
      <TextBlock x:Name="DocName" Text="{Binding Name}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Margin="8,0,0,0" VerticalAlignment="Center"/>
    </DockPanel>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Missing}" Value="True">
        <Setter TargetName="DocIcon" Property="Foreground" Value="{DynamicResource B.Warn}"/>
        <Setter TargetName="DocName" Property="Foreground" Value="{DynamicResource B.SubText}"/>
      </DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Doc.List" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemContainerStyle" Value="{StaticResource Doc.Row}"/>
    <Setter Property="ItemTemplate" Value="{StaticResource Doc.Item}"/>
  </Style>
  <Style x:Key="Doc.Tree" TargetType="TreeView" BasedOn="{StaticResource Tree}"><Setter Property="Margin" Value="8,0,8,0"/></Style>

  <!-- 탭 안 모듈(Register-WtPart)을 그리는 왼쪽 카드: 모듈 줄 → 구분선 → 고른 모듈의 목록(머리 40 · 트리 · 아래 줄). 왼쪽 시작은 카드 제목과 같은 12 -->
  <Style x:Key="Part.Rows" TargetType="StackPanel"><Setter Property="Margin" Value="8,0,8,8"/></Style>
  <Style x:Key="Part.Row" TargetType="RadioButton" BasedOn="{StaticResource Nav}">
    <Setter Property="Height" Value="Auto"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Padding" Value="12,0"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="FontWeight" Value="{DynamicResource F.Body.Weight}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Part.Divider" TargetType="Border">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="BorderThickness" Value="0,1,0,0"/>
    <Setter Property="Margin" Value="12,0,12,4"/>
  </Style>
  <Style x:Key="Part.ListHead" TargetType="DockPanel"><Setter Property="MinHeight" Value="{DynamicResource F.Height.PanelHeader}"/><Setter Property="Margin" Value="12,0,8,0"/></Style>
  <Style x:Key="Part.Tree" TargetType="TreeView" BasedOn="{StaticResource Tree}"><Setter Property="Margin" Value="8,0,8,0"/></Style>
  <Style x:Key="Part.ListFoot" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Margin" Value="8"/></Style>

  <!-- 활성 작업 표. 고르기 열 60: 체크 상자가 왼쪽 32, 이름이 72에 온다. 묶음 머리도 같은 자리에 맞춘다 (값 문서 8절) -->
  <Style x:Key="Task.Check" TargetType="CheckBox">
    <Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="HorizontalAlignment" Value="Stretch"/>
    <Setter Property="Padding" Value="12,8"/>
    <Setter Property="MinHeight" Value="32"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
      <Border x:Name="HitArea" Padding="{TemplateBinding Padding}" Background="Transparent">
        <Border x:Name="Box" Width="16" Height="16" HorizontalAlignment="Left" VerticalAlignment="Center"
          CornerRadius="2" Background="{DynamicResource B.Card}" BorderBrush="{DynamicResource B.InputBorder}" BorderThickness="1">
          <Grid>
            <Path x:Name="Mark" Data="M 2,7 L 6,11 L 12,3" Stroke="{DynamicResource B.OnAccent}" StrokeThickness="2" Visibility="Collapsed"/>
            <Border x:Name="Dash" Width="8" Height="2" Background="{DynamicResource B.OnAccent}" Visibility="Collapsed"/>
          </Grid>
        </Border>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsChecked" Value="{x:Null}"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Dash" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="HitArea" Property="Background" Value="{DynamicResource B.Hover}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="HitArea" Property="Background" Value="{DynamicResource B.AccentSoft}"/></Trigger>
        <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Text}"/><Setter TargetName="Box" Property="BorderThickness" Value="2"/></Trigger>
        <!-- 닫을 수 없는 줄 · 묶음: 값 문서 2절 비활성(Check와 같은 상자), 이유는 툴팁, 올림 바탕 없음 (11-24 실사용) -->
        <Trigger Property="IsEnabled" Value="False"><Setter TargetName="HitArea" Property="Background" Value="Transparent"/><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter TargetName="Mark" Property="Stroke" Value="{DynamicResource B.Text.Disabled}"/><Setter TargetName="Dash" Property="Background" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
  </Style>
  <Style x:Key="Task.GroupCheck" TargetType="CheckBox" BasedOn="{StaticResource Task.Check}"><Setter Property="Padding" Value="4,8,12,8"/></Style>
  <Style x:Key="Task.GroupToggle" TargetType="ToggleButton">
    <Setter Property="Width" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/><Setter Property="AutomationProperties.Name" Value="묶음 펼치기"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton">
      <Border x:Name="Bd" Background="Transparent" CornerRadius="{DynamicResource F.Radius.Control}">
        <TextBlock x:Name="Glyph" Text="&#xE76C;" FontFamily="{DynamicResource Font.Icon}" FontSize="10" Foreground="{DynamicResource B.Text.Secondary}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Glyph" Property="Text" Value="&#xE70D;"/></Trigger>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 묶음 머리: 평평한 한 줄. 펼침 단추 · 체크 상자 · 이름 · 개수 -->
  <Style x:Key="Task.Group" TargetType="Expander">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Expander">
      <DockPanel>
        <Border DockPanel.Dock="Top" MinHeight="{DynamicResource F.Height.Control}" BorderBrush="{DynamicResource B.Border.Muted}" BorderThickness="0,0,0,1">
          <DockPanel>
            <ToggleButton DockPanel.Dock="Left" Style="{StaticResource Task.GroupToggle}" VerticalAlignment="Center" IsChecked="{Binding IsExpanded, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"/>
            <ContentPresenter ContentSource="Header" VerticalAlignment="Center" RecognizesAccessKey="False"/>
          </DockPanel>
        </Border>
        <ContentPresenter x:Name="Body" Visibility="Collapsed"/>
      </DockPanel>
      <ControlTemplate.Triggers><Trigger Property="IsExpanded" Value="True"><Setter TargetName="Body" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Task.Row" TargetType="DataGridRow">
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="DataGridRow">
      <Border Background="{TemplateBinding Background}"><Grid>
        <DataGridCellsPresenter/>
        <Border x:Name="SelectionMark" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed" IsHitTestVisible="False"/>
      </Grid></Border>
      <ControlTemplate.Triggers><Trigger Property="Tag" Value="Selected"><Setter TargetName="SelectionMark" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Setter Property="MinHeight" Value="32"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <!-- 여기서 닫을 수 없는 줄은 누를 수 없으므로 올림 바탕이 없다(apps/design.md 11장, 값 문서 8절 활성 작업) -->
      <DataTrigger Binding="{Binding CanClose}" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/></DataTrigger>
      <Trigger Property="Tag" Value="Selected"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Task.CheckCell" TargetType="DataGridCell" BasedOn="{StaticResource Task.Cell}"><Setter Property="Padding" Value="20,0,0,0"/></Style>
  <!-- 여기서 닫을 수 없는 줄(CanClose 거짓)은 글자 전체를 비활성 글자로. 목록에서 빼지 않고 이유는 체크 상자 툴팁 (값 문서 8절 활성 작업) -->
  <Style x:Key="Task.RowText" TargetType="TextBlock" BasedOn="{StaticResource Task.Text}">
    <Style.Triggers><DataTrigger Binding="{Binding CanClose}" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></DataTrigger></Style.Triggers>
  </Style>
  <!-- 묶음 머리의 이름 · 개수: 묶음 체크 상자(GroupCheck)가 비활성(닫을 수 있는 줄이 없음)이면 같이 흐리게. 펼침 단추는 그대로 쓴다 -->
  <Style x:Key="Task.GroupName" TargetType="TextBlock" BasedOn="{StaticResource T.Strong}">
    <Setter Property="Margin" Value="12,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Style.Triggers><DataTrigger Binding="{Binding IsEnabled, ElementName=GroupCheck}" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Task.GroupCount" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Style.Triggers><DataTrigger Binding="{Binding IsEnabled, ElementName=GroupCheck}" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Task.Title" TargetType="TextBlock" BasedOn="{StaticResource T.Title}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="8,0,16,0"/></Style>
  <Style x:Key="Task.Filter" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <!-- 도면 공통 색(디자인 README 2절 「도면 공통」 · apps/design.md 3.4 · infra-kit xlkit.py P 기준 고정) -->
  <SolidColorBrush x:Key="Diagram.Paper" Color="#FFFFFF"/>
  <SolidColorBrush x:Key="Diagram.Grid" Color="#E4E9EF"/>
  <SolidColorBrush x:Key="Diagram.Ink" Color="#1E2A36"/>
  <SolidColorBrush x:Key="Diagram.Navy" Color="#1F3A5F"/>
  <SolidColorBrush x:Key="Diagram.SubText" Color="#4E5D6C"/>
  <SolidColorBrush x:Key="Diagram.Line" Color="#8C99A8"/>
  <SolidColorBrush x:Key="Diagram.MutedLine" Color="#D5DCE4"/>
  <SolidColorBrush x:Key="Diagram.Chassis" Color="#EEF2F6"/>
  <SolidColorBrush x:Key="Diagram.ChassisRear" Color="#F6F8FA"/>
  <SolidColorBrush x:Key="Diagram.Disk" Color="#C3CCD6"/>
  <SolidColorBrush x:Key="Diagram.TapeBg" Color="#FFF1BF"/>
  <SolidColorBrush x:Key="Diagram.TapeBorder" Color="#E2D089"/>
  <SolidColorBrush x:Key="Diagram.WarnBg" Color="#F8D3D0"/>
  <SolidColorBrush x:Key="Diagram.WarnFg" Color="#9B1C17"/>
  <SolidColorBrush x:Key="Diagram.Use.Svc" Color="#2F6DB5"/>
  <SolidColorBrush x:Key="Diagram.Use.Mgmt" Color="#0B7C7C"/>
  <SolidColorBrush x:Key="Diagram.Use.Bak" Color="#377F3F"/>
  <SolidColorBrush x:Key="Diagram.Use.San" Color="#BF5B14"/>
  <SolidColorBrush x:Key="Diagram.Use.Ic" Color="#7A55B3"/>
  <SolidColorBrush x:Key="Diagram.Use.Con" Color="#5E6B78"/>
  <SolidColorBrush x:Key="Diagram.Use.Pwr" Color="#C73E3A"/>
  <SolidColorBrush x:Key="Diagram.Cat.ServerBg" Color="#E8F2FC"/>
  <SolidColorBrush x:Key="Diagram.Cat.GpuBg" Color="#EDE7F6"/>
  <SolidColorBrush x:Key="Diagram.Cat.StorageBg" Color="#FDF1E6"/>
  <SolidColorBrush x:Key="Diagram.Cat.DaeBg" Color="#FAF4EE"/>
  <SolidColorBrush x:Key="Diagram.Cat.SwitchBg" Color="#E6F4EC"/>
  <SolidColorBrush x:Key="Diagram.Cat.SanBg" Color="#FCECE4"/>
  <SolidColorBrush x:Key="Diagram.Cat.OtherBg" Color="#EEF0F3"/>
  <SolidColorBrush x:Key="Diagram.Aisle.ColdBg" Color="#E3F0FC"/>
  <SolidColorBrush x:Key="Diagram.Aisle.ColdFg" Color="#1E5A9E"/>
  <SolidColorBrush x:Key="Diagram.Aisle.ColdBorder" Color="#9AC4EE"/>
  <SolidColorBrush x:Key="Diagram.Aisle.HotBg" Color="#FCECE8"/>
  <SolidColorBrush x:Key="Diagram.Aisle.HotFg" Color="#A6362E"/>
  <SolidColorBrush x:Key="Diagram.Aisle.HotBorder" Color="#E8B1AA"/>
  <SolidColorBrush x:Key="Diagram.StgBarBg" Color="#FDF7F2"/>
  <SolidColorBrush x:Key="Diagram.StgBarBorder" Color="#D8A17A"/>
  <DrawingBrush x:Key="Diagram.FloorTile" TileMode="Tile" Viewport="0,0,50,50" ViewportUnits="Absolute" Viewbox="0,0,50,50" ViewboxUnits="Absolute">
    <DrawingBrush.Drawing>
      <DrawingGroup>
        <GeometryDrawing Brush="{StaticResource Diagram.ChassisRear}"><GeometryDrawing.Geometry><RectangleGeometry Rect="0,0,50,50"/></GeometryDrawing.Geometry></GeometryDrawing>
        <GeometryDrawing><GeometryDrawing.Pen><Pen Brush="{StaticResource Diagram.MutedLine}" Thickness="1"/></GeometryDrawing.Pen><GeometryDrawing.Geometry><GeometryGroup><LineGeometry StartPoint="49.5,0" EndPoint="49.5,50"/><LineGeometry StartPoint="0,49.5" EndPoint="50,49.5"/></GeometryGroup></GeometryDrawing.Geometry></GeometryDrawing>
      </DrawingGroup>
    </DrawingBrush.Drawing>
  </DrawingBrush>
  <DrawingBrush x:Key="Diagram.RackGridLines" TileMode="Tile" Viewport="0,0,10,22" ViewportUnits="Absolute" Viewbox="0,0,10,22" ViewboxUnits="Absolute">
    <DrawingBrush.Drawing>
      <DrawingGroup>
        <GeometryDrawing Brush="Transparent"><GeometryDrawing.Geometry><RectangleGeometry Rect="0,0,10,22"/></GeometryDrawing.Geometry></GeometryDrawing>
        <GeometryDrawing><GeometryDrawing.Pen><Pen Brush="{StaticResource Diagram.Grid}" Thickness="1"/></GeometryDrawing.Pen><GeometryDrawing.Geometry><LineGeometry StartPoint="0,21.5" EndPoint="10,21.5"/></GeometryDrawing.Geometry></GeometryDrawing>
      </DrawingGroup>
    </DrawingBrush.Drawing>
  </DrawingBrush>
  <!-- 도면 안의 누르는 것(포트 · 장비 · PDU · 상면도 칸): 그림 위 옅은 덧칠로 올림 · 눌림을 보인다 -->
  <Style x:Key="Diagram.Button" TargetType="Button">
    <Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid><ContentPresenter/><Border x:Name="Veil" Background="{StaticResource Diagram.Ink}" CornerRadius="3" Opacity="0" IsHitTestVisible="False"/></Grid>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Veil" Property="Opacity" Value="0.08"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Veil" Property="Opacity" Value="0.16"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Diagram.Veil" TargetType="Border"><Setter Property="Background" Value="{StaticResource Diagram.Ink}"/><Setter Property="Opacity" Value="0"/><Setter Property="IsHitTestVisible" Value="False"/>
    <Style.Triggers><DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="0.06"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Plan.HeadTitle" TargetType="TextBlock" BasedOn="{StaticResource T.Dialog}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 문서 아래 한 줄(번호가 바뀜 · 삭제함 + 실행 취소). 문서 위에 겹쳐 떠서 뜨고 사라져도 문서가 밀리지 않는다 -->
  <Style x:Key="Plan.Notice" TargetType="Border"><Setter Property="MinHeight" Value="36"/><Setter Property="Margin" Value="24,0,24,0"/><Setter Property="VerticalAlignment" Value="Bottom"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <Style x:Key="Ticket.Hint" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="10,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="IsHitTestVisible" Value="False"/></Style>
  <!-- 켜 둔 아이콘 단추(디자인 7절 「버튼」): 필터에 조건이 있음 · 자동 정렬 켜짐 -->
  <Style x:Key="Btn.Icon.On" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="Foreground" Value="{DynamicResource B.Accent}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 올리면 옅게 칠하는 줄과, 그 줄에 올리거나 키보드로 들어갔을 때만 보이는 단추(×) -->
  <Style x:Key="Row.Soft" TargetType="Border">
    <Setter Property="Background" Value="Transparent"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Row.Remove" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Opacity" Value="0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
      <DataTrigger Binding="{Binding IsKeyboardFocusWithin, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <!-- 누르면 열리는 글(줄 안의 넓은 단추): 바탕은 줄이 칠한다 -->
  <Style x:Key="Row.Open" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="Padding" Value="0"/><Setter Property="BorderThickness" Value="0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Text}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="Transparent" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/></Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 펼침 면(New-WtFly, 디자인 7절 「펼침 면」) -->
  <Style x:Key="Fly" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="BorderThickness" Value="1"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Overlay}"/><Setter Property="Padding" Value="4"/>
    <Setter Property="KeyboardNavigation.TabNavigation" Value="Cycle"/><Setter Property="KeyboardNavigation.DirectionalNavigation" Value="Contained"/>
  </Style>
  <Style x:Key="Fly.Item" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="Padding" Value="12,0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center" RecognizesAccessKey="False"/></Border>
        <Border Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{TemplateBinding BorderBrush}"/></Grid>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Fly.Item.On" TargetType="Button" BasedOn="{StaticResource Fly.Item}">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Fly.Check" TargetType="CheckBox" BasedOn="{StaticResource Check}"><Setter Property="Margin" Value="0"/><Setter Property="Padding" Value="12,0"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Fly.Group" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Height" Value="28"/><Setter Property="Padding" Value="12,8,12,0"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Fly.Divider" TargetType="Border"><Setter Property="Height" Value="1"/><Setter Property="Margin" Value="8,4"/><Setter Property="Background" Value="{DynamicResource B.Border.Muted}"/></Style>
  <Style x:Key="Fly.Left" TargetType="Border"><Setter Property="Width" Value="152"/><Setter Property="Padding" Value="4"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,1,0"/></Style>
  <Style x:Key="Fly.Foot" TargetType="Border"><Setter Property="Height" Value="40"/><Setter Property="Padding" Value="8,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <!-- 연락처 카드: 회사명과 부서명(누를 수 없음), 누르면 복사하는 값. 복사하면 2초 동안 체크로 바뀐다(ItemStatus) -->
  <Style x:Key="Fly.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Padding" Value="12,6"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Fly.Copy" TargetType="Button" BasedOn="{StaticResource Fly.Item}">
    <Setter Property="Typography.NumeralAlignment" Value="Tabular"/><Setter Property="ToolTipService.ShowsToolTipOnKeyboardFocus" Value="False"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <DockPanel><TextBlock x:Name="Mark" DockPanel.Dock="Right" Style="{DynamicResource Menu.Icon}" FontSize="14" Text="&#xE8C8;" Margin="8,0,0,0"/><TextBlock Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/></DockPanel>
      </Border>
      <ControlTemplate.Triggers><Trigger Property="AutomationProperties.ItemStatus" Value="복사함"><Setter TargetName="Mark" Property="Text" Value="&#xE73E;"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Fly.Scroll" TargetType="ScrollViewer"><Setter Property="MaxHeight" Value="256"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/><Setter Property="Focusable" Value="False"/></Style>
  <!-- 이름 찾기 목록: 포커스는 글 칸에 두고 고른 줄만 칠한다. 높이는 화면이 네 줄로 정해 두어, 찾은 수가 바뀌어도 면의 크기와 자리가 그대로다. 기본 틀의 안쪽 1만큼 내밀어 네 줄이 다 들어간다 -->
  <Style x:Key="Fly.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="Background" Value="Transparent"/><Setter Property="Focusable" Value="False"/><Setter Property="AutomationProperties.Name" Value="{Binding name}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
      <Grid><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center"/></Border>
        <Border x:Name="Bar" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed"/></Grid>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="Bar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Fly.Contacts" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemContainerStyle" Value="{StaticResource Fly.Row}"/><Setter Property="Margin" Value="-1"/><Setter Property="Padding" Value="0"/><Setter Property="Focusable" Value="False"/>
    <Setter Property="ItemTemplate"><Setter.Value><DataTemplate>
      <DockPanel>
        <TextBlock Text="{Binding name}" MinWidth="48" MaxWidth="160" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
        <TextBlock Style="{DynamicResource T.CaptionMuted}" Margin="8,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"><Run Text="{Binding company, Mode=OneWay}"/><Run Text=" "/><Run Text="{Binding dept, Mode=OneWay}"/></TextBlock>
      </DockPanel>
    </DataTemplate></Setter.Value></Setter>
  </Style>
  <!-- 고를 것이 많은 필터의 항목: 묶음 이름 줄과 체크 줄을 한 목록에 두고 보이는 줄만 만든다. 줄은 @{ Text; Value; On; Group } -->
  <Style x:Key="Fly.Checks" TargetType="ItemsControl">
    <Setter Property="VirtualizingPanel.IsVirtualizing" Value="True"/><Setter Property="VirtualizingPanel.VirtualizationMode" Value="Recycling"/><Setter Property="VirtualizingPanel.ScrollUnit" Value="Pixel"/>
    <Setter Property="ItemsPanel"><Setter.Value><ItemsPanelTemplate><VirtualizingStackPanel/></ItemsPanelTemplate></Setter.Value></Setter>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ItemsControl">
      <ScrollViewer CanContentScroll="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False" Padding="4"><ItemsPresenter/></ScrollViewer>
    </ControlTemplate></Setter.Value></Setter>
    <Setter Property="ItemTemplate"><Setter.Value><DataTemplate>
      <Grid>
        <TextBlock x:Name="Group" Style="{DynamicResource Fly.Group}" Text="{Binding Text}" Visibility="Collapsed"/>
        <CheckBox x:Name="Check" Style="{DynamicResource Fly.Check}" IsChecked="{Binding On, Mode=OneWay}" AutomationProperties.Name="{Binding Text}"><TextBlock Text="{Binding Text}" TextTrimming="CharacterEllipsis"/></CheckBox>
      </Grid>
      <DataTemplate.Triggers><DataTrigger Binding="{Binding Group}" Value="True"><Setter TargetName="Group" Property="Visibility" Value="Visible"/><Setter TargetName="Check" Property="Visibility" Value="Collapsed"/></DataTrigger></DataTemplate.Triggers>
    </DataTemplate></Setter.Value></Setter>
  </Style>
  <!-- 메뉴에서 지금 고른 항목: 목록 선택과 같은 바탕 -->
  <Style x:Key="Menu.Item.Current" TargetType="MenuItem" BasedOn="{StaticResource Home.PinMenuItem}">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
    <Style.Triggers><Trigger Property="IsHighlighted" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 구역 머리(New-WtSectionHead): 이름 · 덧글 … 동작 -->
  <Style x:Key="Section.Head" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/></Style>
  <!-- 마감일 색: 글자 뒤만 칠하고 좌우로 6 내밀어 글자 자리는 그대로. 표 칸(좌우 12)에서는 Tint.Cell -->
  <Style x:Key="Tint.Due" TargetType="Border"><Setter Property="Height" Value="24"/><Setter Property="Padding" Value="6,0"/><Setter Property="Margin" Value="-6,0"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Tint.Cell" TargetType="Border" BasedOn="{StaticResource Tint.Due}"><Setter Property="Height" Value="20"/><Setter Property="Margin" Value="6,0"/></Style>
  <Style x:Key="Tint.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/></Style>
  <!-- 고르는 창 · 고치는 창의 칸 이름표(칸 위 4)와 여럿이 같이 쓰는 목록 상자 -->
  <Style x:Key="Form.Label" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="0,0,0,4"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <!-- 고르기 칸과 나란히 놓는 입력칸: 글자가 같은 자리(왼쪽 10 = 안쪽 8 + 글자 여백 2)에서 시작한다 -->
  <Style x:Key="Form.Input" TargetType="TextBox" BasedOn="{StaticResource Input}"><Setter Property="Padding" Value="8,0"/>
    <Style.Triggers><Trigger Property="Validation.HasError" Value="True"><Setter Property="Padding" Value="8,0,32,0"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Form.Note" TargetType="TextBox" BasedOn="{StaticResource Form.Input}"><Setter Property="AcceptsReturn" Value="True"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalContentAlignment" Value="Top"/><Setter Property="Padding" Value="8,5"/><Setter Property="MinHeight" Value="56"/><Setter Property="MaxHeight" Value="160"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/></Style>
  <Style x:Key="Form.Value" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Padding" Value="0,6"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/></Style>
  <Style x:Key="Form.Pane" TargetType="Border"><Setter Property="Height" Value="280"/><Setter Property="Padding" Value="4"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/></Style>
  <!-- 고치는 줄(New-WtLineEditor, 디자인 7절 「고치는 줄」): 보는 글과 고치는 글의 자리가 같다(상자 선 + 안쪽 + 입력칸 글자 여백 2 = 10 · 6) -->
  <Style x:Key="Line.Row" TargetType="Border" BasedOn="{StaticResource Row.Soft}"><Setter Property="Padding" Value="8,0,4,0"/></Style>
  <Style x:Key="Line.Dot" TargetType="Ellipse"><Setter Property="Width" Value="4"/><Setter Property="Height" Value="4"/><Setter Property="Fill" Value="{DynamicResource B.Border.Control}"/><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Line.Glyph" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="12"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Style>
  <Style x:Key="Line.Text" TargetType="Button" BasedOn="{StaticResource Row.Open}"><Setter Property="Padding" Value="0,6"/><Setter Property="VerticalContentAlignment" Value="Top"/><Setter Property="Cursor" Value="IBeam"/></Style>
  <Style x:Key="Line.Preview" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="Margin" Value="0,2,0,0"/></Style>
  <Style x:Key="Line.Box" TargetType="Border">
    <Setter Property="Margin" Value="-10,2,0,2"/><Setter Property="Padding" Value="7,3"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/><Setter Property="BorderThickness" Value="1"/>
    <Style.Triggers><Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Padding" Value="6,2"/></Trigger></Style.Triggers>
  </Style>
  <!-- 상자가 선을 그리므로 입력칸 자신은 선 · 바탕이 없다 -->
  <Style x:Key="Input.Bare" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Padding" Value="0"/><Setter Property="MinHeight" Value="{DynamicResource F.Body.LineHeight}"/>
    <Style.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderThickness" Value="0"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Line.Note" TargetType="TextBox" BasedOn="{StaticResource Input.Bare}">
    <Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/><Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="AcceptsReturn" Value="True"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalContentAlignment" Value="Top"/><Setter Property="MinHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/><Setter Property="MaxHeight" Value="160"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
  </Style>
  <Style x:Key="Line.NoteHint" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/><Setter Property="Margin" Value="2,0"/><Setter Property="IsHitTestVisible" Value="False"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Line.AddHint" TargetType="TextBlock" BasedOn="{StaticResource Ticket.Hint}"><Setter Property="Margin" Value="0"/></Style>

  <!-- 티켓 표: 머리와 행이 페이지의 같은 열 폭 자원을 쓴다. 행의 칸은 New-WtRowTemplate이 보이는 컬럼만 만든다 -->
  <Style x:Key="Ticket.Head" TargetType="Border" BasedOn="{StaticResource Table.Head}"/>
  <Style x:Key="Ticket.Sort" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="Auto"/><Setter Property="Height" Value="Auto"/>
    <Setter Property="Padding" Value="11,0"/><Setter Property="HorizontalContentAlignment" Value="Left"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="12,0">
        <ContentPresenter HorizontalAlignment="Left" VerticalAlignment="Center"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Ticket.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}"><Setter Property="Padding" Value="0"/></Style>
  <Style x:Key="Ticket.Number" TargetType="TextBlock" BasedOn="{StaticResource Table.CellSub}"><Setter Property="Typography.NumeralAlignment" Value="Tabular"/></Style>
  <!-- 표 칸 안에서 누르는 값: 글자 자리는 옆 칸과 같고 올리면 강조색이 된다. Table.Copy는 복사 아이콘도 보인다 -->
  <Style x:Key="Table.Act" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="MinHeight" Value="24"/><Setter Property="Margin" Value="12,0"/><Setter Property="Padding" Value="0"/>
    <Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Focusable" Value="False"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="Transparent"><TextBlock Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" LineHeight="{DynamicResource F.Caption.LineHeight}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/></Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Pressed}"/></Trigger>
      <Trigger Property="Content" Value="{x:Null}"><Setter Property="Visibility" Value="Collapsed"/></Trigger>
      <Trigger Property="Content" Value=""><Setter Property="Visibility" Value="Collapsed"/></Trigger>
      <Trigger Property="Content"><Trigger.Value><sys:Int32 xmlns:sys="clr-namespace:System;assembly=mscorlib">0</sys:Int32></Trigger.Value><Setter Property="Visibility" Value="Collapsed"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Table.Copy" TargetType="Button" BasedOn="{StaticResource Table.Act}">
    <Setter Property="ToolTip" Value="복사"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="Transparent"><DockPanel>
        <TextBlock x:Name="Mark" DockPanel.Dock="Right" Text="&#xE8C8;" FontFamily="{DynamicResource Font.Icon}" FontSize="14" Margin="8,0,0,0" VerticalAlignment="Center" Visibility="Hidden"/>
        <TextBlock Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" LineHeight="{DynamicResource F.Caption.LineHeight}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
      </DockPanel></Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="AutomationProperties.ItemStatus" Value="복사함"><Setter TargetName="Mark" Property="Visibility" Value="Visible"/><Setter TargetName="Mark" Property="Text" Value="&#xE73E;"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Ticket.List" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemContainerStyle" Value="{StaticResource Ticket.Row}"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="VirtualizingPanel.CacheLength" Value="0.5,0.5"/>
  </Style>
  <Style x:Key="Ticket.Contacts" TargetType="ListBox" BasedOn="{StaticResource Ticket.List}">
    <Setter Property="ItemContainerStyle"><Setter.Value><Style TargetType="ListBoxItem" BasedOn="{StaticResource Ticket.Row}"><Setter Property="AutomationProperties.Name" Value="{Binding name}"/></Style></Setter.Value></Setter>
  </Style>
  <Style x:Key="Ticket.Calendar" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="Margin" Value="0,0,2,0"/></Style>
  <!-- 티켓 페이지: 오른쪽 구역과 정보 줄 -->
  <Style x:Key="Ticket.Side" TargetType="Border"><Setter Property="Width" Value="321"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="1,0,0,0"/></Style>
  <Style x:Key="Ticket.InfoLabel" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Width" Value="88"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="Padding" Value="0,0,8,0"/></Style>
  <Style x:Key="Ticket.InfoRow" TargetType="DockPanel"><Setter Property="MinHeight" Value="28"/></Style>
  <!-- 상태 셋: 글로 늘어놓고 지금 것만 칠한다. 굵은 글자 폭은 Seg.Text가 늘 잡아 둔다 -->
  <Style x:Key="Ticket.Status" TargetType="RadioButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Setter Property="Background" Value="Transparent"/><Setter Property="Height" Value="24"/><Setter Property="Padding" Value="6,0"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/><Setter Property="ContentTemplate" Value="{StaticResource Seg.Text}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 체크 줄: 상자(왼쪽 8부터 글 앞까지가 누르는 자리)와 글을 나눈다. 글은 참고가 있을 때만 누를 수 있고, 가는 밑줄로만 알린다 -->
  <Style x:Key="Ticket.CheckBox" TargetType="CheckBox">
    <Setter Property="Width" Value="34"/><Setter Property="Height" Value="28"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
      <Border Background="Transparent">
        <Border x:Name="Box" Width="16" Height="16" Margin="8,0,0,0" HorizontalAlignment="Left" VerticalAlignment="Center" CornerRadius="2" Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Control}" BorderThickness="1">
          <TextBlock x:Name="Mark" Text="&#xE73E;" FontFamily="{DynamicResource Font.Icon}" FontSize="12" Foreground="{DynamicResource B.OnAccent}" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/>
        </Border>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Ticket.CheckText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Ticket.CheckText.Done" TargetType="TextBlock" BasedOn="{StaticResource Ticket.CheckText}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Style>
  <Style x:Key="Ticket.NoteLine" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="MinHeight" Value="0"/><Setter Property="Padding" Value="0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid Background="Transparent" Height="24">
        <TextBlock x:Name="Label" Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" LineHeight="{DynamicResource F.Body.LineHeight}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
        <Border Height="1" VerticalAlignment="Bottom" Margin="0,0,0,2" Background="{TemplateBinding BorderBrush}"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource B.Accent.Pressed}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Ticket.NoteLine.Done" TargetType="Button" BasedOn="{StaticResource Ticket.NoteLine}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Note.Body" TargetType="DockPanel"><Setter Property="Margin" Value="24,20,16,16"/></Style>
  <!-- 기록: 날짜 80 · 시각 52 · 글 · 더 보기 28 · 첨부 52, 사이 4 -->
  <Style x:Key="Ticket.Time" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="MinHeight" Value="0"/><Setter Property="Height" Value="20"/><Setter Property="Padding" Value="5,0"/><Setter Property="Margin" Value="-6,0,0,0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Top"/>
    <Setter Property="Typography.NumeralAlignment" Value="Tabular"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 티켓의 사람 한 줄: 정보와 같은 열(역할 88 + 이름). 펼침이 열린 동안 줄의 Tag가 card · role이고 올린 모양을 지킨다 -->
  <Style x:Key="Ticket.Person" TargetType="Border" BasedOn="{StaticResource Row.Soft}">
    <Setter Property="MinHeight" Value="28"/><Setter Property="Cursor" Value="Hand"/>
    <Style.Triggers>
      <Trigger Property="Tag" Value="card"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="Tag" Value="role"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 역할: 기록의 시각처럼 올리면 선이 생긴다. 앞 줄과 같은 역할(.Same)은 줄에 올리거나 들어갔을 때만 보인다 -->
  <Style x:Key="Ticket.Role" TargetType="Button" BasedOn="{StaticResource Ticket.Time}">
    <Setter Property="Margin" Value="2,0,0,0"/><Setter Property="MaxWidth" Value="94"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers><DataTrigger Binding="{Binding Tag, RelativeSource={RelativeSource AncestorType=Border}}" Value="role"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Ticket.Role.Same" TargetType="Button" BasedOn="{StaticResource Ticket.Role}">
    <Setter Property="Opacity" Value="0"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
      <DataTrigger Binding="{Binding IsKeyboardFocusWithin, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
      <DataTrigger Binding="{Binding Tag, RelativeSource={RelativeSource AncestorType=Border}}" Value="role"><Setter Property="Opacity" Value="1"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Ticket.RoleText" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Ticket.PersonName" TargetType="Button" BasedOn="{StaticResource Row.Open}"><Setter Property="MinHeight" Value="28"/></Style>
  <Style x:Key="Ticket.RoleSlot" TargetType="Grid"><Setter Property="Width" Value="96"/></Style>
  <Style x:Key="Ticket.PersonAdd" TargetType="TextBox" BasedOn="{StaticResource Form.Input}"><Setter Property="MinHeight" Value="28"/><Setter Property="MaxLength" Value="100"/></Style>
  <Style x:Key="Ticket.AttachTag" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="MinHeight" Value="0"/><Setter Property="Height" Value="20"/><Setter Property="Padding" Value="6,0"/>
    <Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Typography.NumeralAlignment" Value="Tabular"/>
  </Style>
  <Style x:Key="Ticket.RecordMore" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Opacity" Value="0"/><Setter Property="Margin" Value="4,-4,0,-4"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="IsTabStop" Value="False"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=ListBoxItem}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
      <DataTrigger Binding="{Binding IsSelected, RelativeSource={RelativeSource AncestorType=ListBoxItem}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Ticket.Records" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="Padding" Value="0"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="Margin" Value="44,4,16,8"/>
    <Setter Property="ScrollViewer.VerticalScrollBarVisibility" Value="Auto"/>
    <Setter Property="VirtualizingPanel.ScrollUnit" Value="Pixel"/><Setter Property="VirtualizingPanel.VirtualizationMode" Value="Standard"/>
    <Setter Property="ItemTemplate"><Setter.Value><DataTemplate>
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="84"/><ColumnDefinition Width="56"/><ColumnDefinition/><ColumnDefinition Width="32"/><ColumnDefinition Width="56"/></Grid.ColumnDefinitions>
        <TextBlock Style="{DynamicResource T.CaptionMuted}" Typography.NumeralAlignment="Tabular" VerticalAlignment="Top" Margin="0,2,0,0" TextWrapping="NoWrap"/>
        <Button Grid.Column="1" Style="{DynamicResource Ticket.Time}"/>
        <TextBlock Grid.Column="2" Style="{DynamicResource T.Body}" MaxWidth="760" HorizontalAlignment="Left" VerticalAlignment="Top"/>
        <Button Grid.Column="3" Style="{DynamicResource Ticket.RecordMore}" ToolTip="더 보기" AutomationProperties.Name="기록 더 보기"><TextBlock Style="{DynamicResource T.Icon}" Text="&#xE712;"/></Button>
        <Button Grid.Column="4" Style="{DynamicResource Ticket.AttachTag}"/>
      </Grid>
    </DataTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Ticket.Record" TargetType="ListBoxItem">
    <Setter Property="MinHeight" Value="32"/><Setter Property="Padding" Value="8,6"/><Setter Property="Background" Value="Transparent"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem"><Border Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}"><ContentPresenter/></Border></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Ticket.Composer" TargetType="Border">
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="7,3,3,3"/>
    <Style.Triggers>
      <Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Padding" Value="6,2,2,2"/></Trigger>
      <Trigger Property="Tag" Value="drop"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Padding" Value="6,2,2,2"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 새 티켓의 사람 칸: 조건 칩과 같은 칩을 담는 입력칸. 칩이 넘치면 다음 줄 -->
  <Style x:Key="Ticket.Tokens" TargetType="Border">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="3"/><Setter Property="Cursor" Value="IBeam"/>
    <Style.Triggers>
      <Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Padding" Value="2"/></Trigger>
      <Trigger Property="Tag" Value="error"><Setter Property="BorderBrush" Value="{DynamicResource B.Status.Error.Icon}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Ticket.TokenInput" TargetType="TextBox" BasedOn="{StaticResource Input.Bare}"><Setter Property="MinWidth" Value="120"/><Setter Property="Height" Value="24"/><Setter Property="Margin" Value="4,0,4,4"/><Setter Property="MaxLength" Value="100"/></Style>
  <Style x:Key="Ticket.DraftChip" TargetType="Border">
    <Setter Property="Height" Value="24"/><Setter Property="CornerRadius" Value="4"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Margin" Value="0,0,4,4"/>
    <Setter Property="Padding" Value="8,0,0,0"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
  </Style>
  <Style x:Key="Ticket.DraftChipError" TargetType="Border" BasedOn="{StaticResource Ticket.DraftChip}"><Setter Property="BorderBrush" Value="{DynamicResource B.Status.Error.Icon}"/></Style>
  <Style x:Key="Ticket.Notice" TargetType="Border" BasedOn="{StaticResource Plan.Notice}"/>
  <Style x:Key="Ticket.RecordNotice" TargetType="Border" BasedOn="{StaticResource Plan.Notice}"><Setter Property="Margin" Value="52,0,24,8"/></Style>
  <!-- 조건 칩의 글: 누르면 그 칸의 필터가 열린다 -->
  <Style x:Key="Chip.Open" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="MinHeight" Value="0"/><Setter Property="Height" Value="{DynamicResource F.Height.FilterChip}"/><Setter Property="Padding" Value="7,0,4,0"/><Setter Property="BorderThickness" Value="1,0,0,0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="Transparent"/></Trigger></Style.Triggers>
  </Style>
  <!-- 응답 폼: 값 표와 메일 미리보기. 메일 색 · 글꼴은 보내는 메일 그대로라 파스텔과 글자 크기 설정을 따르지 않는다 -->
  <Style x:Key="Reply.Side" TargetType="Border"><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,1,0"/></Style>
  <Style x:Key="Reply.Name" TargetType="Button" BasedOn="{StaticResource Btn.Flat}"><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="-9,0,0,0"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <Style x:Key="Reply.Sheet" TargetType="Border"><Setter Property="Margin" Value="0,4,0,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/></Style>
  <Style x:Key="Reply.Row" TargetType="Border"><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Reply.RowFirst" TargetType="Border" BasedOn="{StaticResource Reply.Row}"><Setter Property="BorderThickness" Value="0"/></Style>
  <Style x:Key="Reply.Label" TargetType="Border"><Setter Property="Width" Value="112"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,1,0"/></Style>
  <Style x:Key="Reply.LabelText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="12,10,8,10"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Reply.Value" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="Transparent"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Padding" Value="8,6"/><Setter Property="MinHeight" Value="36"/><Setter Property="VerticalContentAlignment" Value="Top"/>
    <Setter Property="AcceptsReturn" Value="True"/><Setter Property="TextWrapping" Value="Wrap"/>
    <Style.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Reply.Gap" TargetType="TextBox" BasedOn="{StaticResource Reply.Value}"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/></Style>
  <Style x:Key="Reply.Skip" TargetType="Button" BasedOn="{StaticResource Checklist.ActionLink}">
    <Setter Property="Opacity" Value="0"/><Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Margin" Value="0,6,6,0"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
      <DataTrigger Binding="{Binding IsKeyboardFocusWithin, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Reply.Source" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontSize" Value="{DynamicResource F.Code}"/><Setter Property="TextBlock.LineHeight" Value="22"/><Setter Property="Padding" Value="14,11"/>
    <Setter Property="AcceptsReturn" Value="True"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalContentAlignment" Value="Top"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
  </Style>
  <SolidColorBrush x:Key="Mail.Ink" Color="#000000"/><SolidColorBrush x:Key="Mail.Line" Color="#BFBFBF"/><SolidColorBrush x:Key="Mail.Head" Color="#F2F2F2"/>
  <Style x:Key="Mail.Page" TargetType="RichTextBox">
    <Setter Property="IsReadOnly" Value="True"/><Setter Property="IsDocumentEnabled" Value="True"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Padding" Value="19,20,19,24"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
    <Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/><Setter Property="Foreground" Value="{StaticResource Mail.Ink}"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="FontFamily" Value="Malgun Gothic"/><Setter Property="FontSize" Value="13.333"/>
  </Style>
  <Style x:Key="Mail.Doc" TargetType="FlowDocument"><Setter Property="FontFamily" Value="Malgun Gothic"/><Setter Property="FontSize" Value="13.333"/><Setter Property="LineHeight" Value="21.333"/><Setter Property="Foreground" Value="{StaticResource Mail.Ink}"/><Setter Property="PagePadding" Value="0"/><Setter Property="TextAlignment" Value="Left"/></Style>
  <Style x:Key="Mail.P" TargetType="Paragraph"><Setter Property="Margin" Value="0"/></Style>
  <Style x:Key="Mail.List" TargetType="List"><Setter Property="Margin" Value="0"/><Setter Property="Padding" Value="28,0,0,0"/><Setter Property="MarkerStyle" Value="Decimal"/></Style>
  <Style x:Key="Mail.Table" TargetType="Table"><Setter Property="Margin" Value="0,3"/><Setter Property="CellSpacing" Value="0"/><Setter Property="BorderBrush" Value="{StaticResource Mail.Line}"/><Setter Property="BorderThickness" Value="1,1,0,0"/></Style>
  <Style x:Key="Mail.Td" TargetType="TableCell"><Setter Property="Padding" Value="8,4"/><Setter Property="BorderBrush" Value="{StaticResource Mail.Line}"/><Setter Property="BorderThickness" Value="0,0,1,1"/></Style>
  <Style x:Key="Mail.Th" TargetType="TableCell" BasedOn="{StaticResource Mail.Td}"><Setter Property="Background" Value="{StaticResource Mail.Head}"/></Style>
  <Style x:Key="Mail.Gap" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></Style>
  <Style x:Key="Mail.Now" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/></Style>
  <Style x:Key="Mail.GapNow" TargetType="Run" BasedOn="{StaticResource Mail.Gap}"><Setter Property="TextDecorations" Value="Underline"/></Style>
  <Style x:Key="Share.Line" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Sync.Sub" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/></Style>

  <!-- 응답 폼의 넓힌 화면: 왼쪽은 넣는 것(값 표, 대장의 값, 원문), 오른쪽은 나오는 것(작업, 메일) -->
  <Style x:Key="Reply.Values" TargetType="StackPanel"><Setter Property="Margin" Value="0,0,20,16"/>
    <Style.Triggers><DataTrigger Binding="{Binding ComputedVerticalScrollBarVisibility, RelativeSource={RelativeSource AncestorType=ScrollViewer}}" Value="Visible"><Setter Property="Margin" Value="0,0,8,16"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Reply.LabelBare" TargetType="Border" BasedOn="{StaticResource Reply.Label}"><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="Transparent"/></Style>
  <Style x:Key="Reply.Auto" TargetType="Border" BasedOn="{StaticResource Reply.Sheet}"><Setter Property="Margin" Value="0,8,0,0"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/></Style>
  <Style x:Key="Reply.Given" TargetType="TextBox" BasedOn="{StaticResource Reply.Value}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/></Style>
  <!-- 대장의 표 안에서 직접 쓸 칸(이 응답에서 바꾼 칸, 대장에서 빈 칸)만 흰 면 -->
  <Style x:Key="Reply.Own" TargetType="TextBox" BasedOn="{StaticResource Reply.Value}"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/></Style>
  <Style x:Key="Reply.Keep" TargetType="Button" BasedOn="{StaticResource Checklist.ActionLink}"><Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Margin" Value="0,6,6,0"/></Style>
  <Style x:Key="Reply.Pick" TargetType="Button" BasedOn="{StaticResource Combo.Button}"><Setter Property="Cursor" Value="Hand"/><Setter Property="Padding" Value="10,0,32,0"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Reply.Pick.Gap" TargetType="Button" BasedOn="{StaticResource Reply.Pick}"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 고르는 목록: 포커스는 찾기 칸에 두고 고른 줄만 칠한다. 묶음 이름 줄은 고를 수 없다 -->
  <Style x:Key="Reply.ChoiceRow" TargetType="ListBoxItem" BasedOn="{StaticResource Fly.Row}">
    <Setter Property="AutomationProperties.Name" Value="{Binding Title}"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
      <Grid><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
        <Border x:Name="Bar" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed"/></Grid>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="Bar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><DataTrigger Binding="{Binding Head}" Value="True"><Setter Property="IsEnabled" Value="False"/><Setter Property="Background" Value="Transparent"/><Setter Property="MinHeight" Value="28"/><Setter Property="Cursor" Value="Arrow"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Reply.Choices" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemContainerStyle" Value="{StaticResource Reply.ChoiceRow}"/><Setter Property="Margin" Value="0,4,0,0"/><Setter Property="Padding" Value="0"/><Setter Property="Focusable" Value="False"/><Setter Property="MaxHeight" Value="288"/><Setter Property="VirtualizingPanel.ScrollUnit" Value="Pixel"/>
    <Setter Property="ItemTemplate"><Setter.Value><DataTemplate>
      <DockPanel>
        <TextBlock x:Name="Sub" DockPanel.Dock="Right" Style="{DynamicResource T.CaptionMuted}" MaxWidth="176" Margin="12,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding Sub}"/>
        <TextBlock x:Name="Main" Style="{DynamicResource Share.Line}" Text="{Binding Title}"/>
      </DockPanel>
      <DataTemplate.Triggers><DataTrigger Binding="{Binding Head}" Value="True"><Setter TargetName="Main" Property="Style" Value="{DynamicResource Sync.Sub}"/><Setter TargetName="Main" Property="VerticalAlignment" Value="Bottom"/></DataTrigger></DataTemplate.Triggers>
    </DataTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Reply.Tool" TargetType="Button" BasedOn="{StaticResource Checklist.ActionLinkMuted}"><Setter Property="Padding" Value="6,0"/></Style>
  <Style x:Key="Reply.ToolCode" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Reply.GuideCode" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></Style>
  <!-- 원문 뒤에 까는 {값}의 바탕 -->
  <Style x:Key="Reply.Token" TargetType="Border"><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Small}"/><Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/></Style>
  <!-- 복사할 줄: 이름표 96, 글, 덧글, 단추 28. 글은 76까지 늘고 그 뒤는 안에서 스크롤. 본문을 복사했는데 남은 줄은 이름표만 칠한다(Copy.Left) -->
  <Style x:Key="Copy.Row" TargetType="Border"><Setter Property="MinHeight" Value="36"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/></Style>
  <Style x:Key="Copy.LabelBox" TargetType="Border"><Setter Property="Margin" Value="-6,8,-2,0"/><Setter Property="Padding" Value="6,2,4,2"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Copy.Left" TargetType="Border" BasedOn="{StaticResource Copy.LabelBox}"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/></Style>
  <Style x:Key="Copy.Label" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Copy.LabelLeft" TargetType="TextBlock" BasedOn="{StaticResource Copy.Label}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></Style>
  <Style x:Key="Copy.Scroll" TargetType="ScrollViewer" BasedOn="{StaticResource {x:Type ScrollViewer}}"><Setter Property="MaxHeight" Value="76"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/><Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/><Setter Property="Focusable" Value="False"/></Style>
  <Style x:Key="Copy.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Margin" Value="0,8"/></Style>
  <Style x:Key="Copy.Code" TargetType="TextBlock" BasedOn="{StaticResource Copy.Text}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/><Setter Property="LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/><Setter Property="Margin" Value="0,10,0,8"/></Style>
  <Style x:Key="Copy.Note" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="12,10,0,8"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/></Style>
  <Style x:Key="Copy.NoteBad" TargetType="TextBlock" BasedOn="{StaticResource Copy.Note}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <Style x:Key="Copy.Button" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Margin" Value="0,4"/></Style>
  <Style x:Key="Copy.Done" TargetType="Button" BasedOn="{StaticResource Copy.Button}"><Setter Property="Foreground" Value="{DynamicResource B.Accent}"/></Style>
  <!-- 설정 · 도움말의 갈래와 하위 탭(디자인 7절 「갈래와 하위 탭」). 창 이름은 TabControl.Tag, 아이콘 글리프와 찾은 개수는 그 요소의 자원(Util.Glyph · Util.Count)으로 준다 -->
  <Style x:Key="Util.NavHost" TargetType="TabControl">
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Padding" Value="0"/><Setter Property="TabStripPlacement" Value="Left"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabControl">
      <Grid KeyboardNavigation.TabNavigation="Local">
        <Grid.ColumnDefinitions><ColumnDefinition Width="192"/><ColumnDefinition Width="10000*" MaxWidth="1072"/><ColumnDefinition/></Grid.ColumnDefinitions>
        <DockPanel KeyboardNavigation.TabIndex="1">
          <Grid DockPanel.Dock="Top" Height="{DynamicResource F.Height.Header}"><TextBlock x:Name="NavTitle" Text="{Binding Tag, RelativeSource={RelativeSource TemplatedParent}}" Style="{DynamicResource T.Dialog}" Margin="12,0" VerticalAlignment="Center"/></Grid>
          <StackPanel IsItemsHost="True" KeyboardNavigation.TabNavigation="Once" KeyboardNavigation.DirectionalNavigation="Cycle"/>
        </DockPanel>
        <ContentPresenter x:Name="PART_SelectedContentHost" Grid.Column="1" ContentSource="SelectedContent" KeyboardNavigation.TabIndex="2"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Util.NavItem" TargetType="TabItem">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="Transparent"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/><Setter Property="Margin" Value="0,0,8,4"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabItem">
      <Grid>
        <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="12,0">
          <StackPanel Orientation="Horizontal">
            <TextBlock x:Name="Icon" Text="{DynamicResource Util.Glyph}" Style="{DynamicResource T.NavIcon}"/>
            <ContentPresenter ContentSource="Header" Margin="12,0,0,0" VerticalAlignment="Center" RecognizesAccessKey="False"/>
          </StackPanel>
        </Border>
        <Border x:Name="Bar" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed"/>
      </Grid>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="Bar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/></Trigger>
      <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Util.Head" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="8,0"/></Style>
  <Style x:Key="Util.Tabs" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Padding" Value="8,6,4,2"/><Setter Property="Margin" Value="0,0,0,8"/></Style>
  <Style x:Key="Util.Tab" TargetType="RadioButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="Transparent"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Margin" Value="0,0,4,4"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/><Setter Property="ContentTemplate" Value="{StaticResource Seg.Text}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
      <Grid>
        <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="12,0"><StackPanel Orientation="Horizontal"><ContentPresenter VerticalAlignment="Center"/>
          <TextBlock x:Name="Count" Text="{DynamicResource Util.Count}" FontSize="{DynamicResource F.Caption}" FontWeight="Normal" Margin="6,0,0,0" VerticalAlignment="Center"/></StackPanel></Border>
        <Border Height="2" Margin="12,0" VerticalAlignment="Bottom" Background="{TemplateBinding BorderBrush}"/>
      </Grid>
      <ControlTemplate.Triggers><Trigger SourceName="Count" Property="Text" Value=""><Setter TargetName="Count" Property="Visibility" Value="Collapsed"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Util.Body" TargetType="StackPanel"/>
  <Style x:Key="Util.Card" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Margin" Value="0,0,0,8"/></Style>
  <Style x:Key="Util.Group" TargetType="DockPanel"><Setter Property="Height" Value="36"/><Setter Property="Margin" Value="8,0"/></Style>
  <Style x:Key="Util.CardHead" TargetType="Border"><Setter Property="MinHeight" Value="48"/><Setter Property="Padding" Value="20,0,12,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/></Style>
  <Style x:Key="Util.Badge" TargetType="Border"><Setter Property="Height" Value="{DynamicResource F.Height.Chip}"/><Setter Property="Padding" Value="6,0"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="{DynamicResource B.Status.Neutral.Bg}"/></Style>
  <Style x:Key="Util.Badge.On" TargetType="Border" BasedOn="{StaticResource Util.Badge}"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Style>
  <!-- 설정 행: 이름은 왼쪽, 값은 오른쪽 끝. 카드의 첫 행은 위 선이 없다 -->
  <Style x:Key="Setting.Row" TargetType="Border"><Setter Property="MinHeight" Value="52"/><Setter Property="Padding" Value="20,8"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <Style x:Key="Setting.RowFirst" TargetType="Border" BasedOn="{StaticResource Setting.Row}"><Setter Property="BorderThickness" Value="0"/></Style>
  <Style x:Key="Setting.Name" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="Margin" Value="0,0,16,0"/></Style>
  <Style x:Key="Setting.Path" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/><Setter Property="LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="0,0,8,0"/></Style>
  <Style x:Key="Setting.Day" TargetType="CheckBox">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Width" Value="36"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox"><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 기능 켜고 끄기 한 줄 44. 카드 모서리에 닿는 줄은 그 요소의 자원 Setting.Corner로 모서리를 맞춘다 -->
  <CornerRadius x:Key="Setting.Corner">0</CornerRadius>
  <Style x:Key="Setting.Feature" TargetType="CheckBox" BasedOn="{StaticResource Check}">
    <Setter Property="Margin" Value="0"/><Setter Property="MinHeight" Value="44"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
      <Border x:Name="HitArea" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource Setting.Corner}" Padding="20,0">
        <DockPanel>
          <Border x:Name="Box" DockPanel.Dock="Left" Width="16" Height="16" CornerRadius="2" Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Control}" BorderThickness="1" VerticalAlignment="Center">
            <Grid><TextBlock x:Name="Mark" Text="&#xE73E;" FontFamily="{DynamicResource Font.Icon}" FontSize="12" Foreground="{DynamicResource B.OnAccent}" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/><Border x:Name="Dash" Width="8" Height="2" Background="{DynamicResource B.OnAccent}" Visibility="Collapsed"/></Grid>
          </Border>
          <ContentPresenter Margin="12,0,0,0" VerticalAlignment="Center" HorizontalAlignment="Stretch" RecognizesAccessKey="False"/>
        </DockPanel>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="HitArea" Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="HitArea" Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsChecked" Value="{x:Null}"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Dash" Property="Visibility" Value="Visible"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsChecked" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Setting.FeatureFirst" TargetType="CheckBox" BasedOn="{StaticResource Setting.Feature}"><Setter Property="BorderThickness" Value="0"/><Style.Triggers><Trigger Property="IsChecked" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></Trigger></Style.Triggers></Style>
  <!-- 이름표 없이 카드 폭을 다 쓰는 표(컬럼): 머리 32 · 줄 32, 줄 사이 선 1 -->
  <Style x:Key="Setting.Table" TargetType="StackPanel"><Setter Property="Margin" Value="0,4"/></Style>
  <Style x:Key="Setting.TableHead" TargetType="Border"><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="Padding" Value="20,0"/></Style>
  <Style x:Key="Setting.TableRow" TargetType="Border"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="Padding" Value="0,0,20,0"/><Setter Property="Focusable" Value="True"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Setting.TableText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="0,0,8,0"/></Style>
  <Style x:Key="Setting.TableSub" TargetType="TextBlock" BasedOn="{StaticResource Setting.TableText}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="LineHeight" Value="{DynamicResource F.Caption.LineHeight}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/></Style>
  <Style x:Key="Setting.Grip" TargetType="Border"><Setter Property="Width" Value="20"/><Setter Property="Background" Value="Transparent"/><Setter Property="Cursor" Value="SizeNS"/><Setter Property="Opacity" Value="0"/>
    <Style.Triggers><DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Setting.DropLine" TargetType="Border"><Setter Property="Height" Value="2"/><Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="IsHitTestVisible" Value="False"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Setting.Tint" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="Padding" Value="5,0,9,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/></Style>
  <Style x:Key="Setting.TintBox" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="Padding" Value="6,0"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Setting.Swatch" TargetType="Button">
    <Setter Property="Width" Value="28"/><Setter Property="Height" Value="28"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}"/></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Setting.Swatch.On" TargetType="Button" BasedOn="{StaticResource Setting.Swatch}"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/></Style>
  <Style x:Key="Setting.Notice" TargetType="Border"><Setter Property="Height" Value="40"/><Setter Property="Padding" Value="20,0,12,0"/><Setter Property="VerticalAlignment" Value="Bottom"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Card}"/></Style>
  <!-- 도움말: 키캡과 단축키 줄, 정보 -->
  <Style x:Key="Key.Cap" TargetType="Border"><Setter Property="Height" Value="24"/><Setter Property="MinWidth" Value="24"/><Setter Property="Padding" Value="6,0"/><Setter Property="Margin" Value="0,2,4,2"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="BorderThickness" Value="1,1,1,2"/></Style>
  <Style x:Key="Key.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Key.Or" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="4,0,8,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Key.Row" TargetType="Border"><Setter Property="MinHeight" Value="40"/><Setter Property="Padding" Value="20,6"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <Style x:Key="Key.RowFirst" TargetType="Border" BasedOn="{StaticResource Key.Row}"><Setter Property="BorderThickness" Value="0"/></Style>
  <Style x:Key="Key.Hit" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/><Setter Property="TextDecorations" Value="Underline"/></Style>
  <Style x:Key="Info.Logo" TargetType="Border"><Setter Property="Width" Value="40"/><Setter Property="Height" Value="40"/><Setter Property="CornerRadius" Value="8"/><Setter Property="Background" Value="{DynamicResource B.Text.Primary}"/></Style>
  <Style x:Key="Info.LogoText" TargetType="TextBlock" BasedOn="{StaticResource Shell.BrandLetter}"><Setter Property="FontSize" Value="22"/></Style>
  <Style x:Key="Info.Path" TargetType="Border"><Setter Property="Padding" Value="12,7"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Info.PathText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/><Setter Property="LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/></Style>
  <Style x:Key="Info.Number" TargetType="Border"><Setter Property="Width" Value="24"/><Setter Property="Height" Value="24"/><Setter Property="CornerRadius" Value="12"/><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Info.NumberText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Plan.NoticeText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="MaxHeight" Value="40"/><Setter Property="Margin" Value="0,2"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Plan.NoticeUndo" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="4,0,0,0"/></Style>

</ResourceDictionary>
'@
    Document = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">
  <!-- 작업계획서(디자인 README 8절 「작업계획서 모듈」). Doc.*는 docx와 같은 문서 색이라 파스텔과 상관없이 고정이다 -->
  <SolidColorBrush x:Key="Doc.Ink" Color="#111111"/>
  <SolidColorBrush x:Key="Doc.Frame" Color="#666666"/>
  <SolidColorBrush x:Key="Doc.Line" Color="#A6A6A6"/>
  <SolidColorBrush x:Key="Doc.Label" Color="#EEEEEE"/>
  <SolidColorBrush x:Key="Doc.StepHead" Color="#E8E8E8"/>
  <SolidColorBrush x:Key="Doc.StepNo" Color="#F2F2F2"/>
  <SolidColorBrush x:Key="Doc.StepName" Color="#6EADFF"/>
  <SolidColorBrush x:Key="Doc.Found" Color="#FFE27A"/>
  <SolidColorBrush x:Key="Doc.FoundNow" Color="#FFB340"/>
  <!-- 표의 고정 폭 열(배율 1 기준). 글자 크기를 바꾸면 Set-WtPlanColumns가 같은 비율로 바꾼다 -->
  <GridLength x:Key="Plan.Col.Label">88</GridLength>
  <GridLength x:Key="Plan.Col.Side">136</GridLength>
  <GridLength x:Key="Plan.Col.Sign">128</GridLength>
  <GridLength x:Key="Plan.Col.Step">52</GridLength>
  <GridLength x:Key="Plan.Col.Time">84</GridLength>
  <GridLength x:Key="Plan.Col.Who">94</GridLength>
  <Style x:Key="Plan.List" TargetType="ListBox" BasedOn="{StaticResource List}"><Setter Property="Margin" Value="8,0,8,8"/><Setter Property="ItemContainerStyle" Value="{DynamicResource Plan.ListRow}"/><Setter Property="ItemTemplate" Value="{DynamicResource Plan.ListItem}"/></Style>
  <Style x:Key="Plan.ListRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row.TwoLine}">
    <Setter Property="AutomationProperties.Name" Value="{Binding Name}"/><Setter Property="ToolTip" Value="{Binding Tip}"/>
    <Style.Triggers><DataTrigger Binding="{Binding IsHead}" Value="True">
      <Setter Property="IsEnabled" Value="False"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Background" Value="Transparent"/><Setter Property="Cursor" Value="Arrow"/>
    </DataTrigger></Style.Triggers>
  </Style>
  <DataTemplate x:Key="Plan.ListItem">
    <Grid>
      <TextBlock x:Name="HeadText" Text="{Binding Title}" Style="{DynamicResource T.CaptionMuted}" Visibility="Collapsed" VerticalAlignment="Center"/>
      <StackPanel x:Name="BodyPanel">
        <TextBlock x:Name="TitleText" Text="{Binding Title}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
        <DockPanel>
          <TextBlock x:Name="StateIcon" DockPanel.Dock="Left" Text="{Binding Icon}" Style="{DynamicResource Plan.StateIcon}" Margin="0,0,4,0"/>
          <TextBlock Text="{Binding Sub}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
        </DockPanel>
      </StackPanel>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding IsHead}" Value="True"><Setter TargetName="HeadText" Property="Visibility" Value="Visible"/><Setter TargetName="BodyPanel" Property="Visibility" Value="Collapsed"/></DataTrigger>
      <DataTrigger Binding="{Binding Icon}" Value=""><Setter TargetName="StateIcon" Property="Visibility" Value="Collapsed"/></DataTrigger>
      <DataTrigger Binding="{Binding Faint}" Value="True"><Setter TargetName="TitleText" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Plan.StateIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Icon}"/></Style>
  <Style x:Key="Plan.StateIcon.Success" TargetType="TextBlock" BasedOn="{StaticResource Plan.StateIcon}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Success.Icon}"/></Style>
  <Style x:Key="Plan.Head" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="24,0,16,0"/></Style>
  <Style x:Key="Plan.FindRows" TargetType="StackPanel"><Setter Property="Margin" Value="24,0,16,0"/></Style>
  <Style x:Key="Plan.HeadButtons" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <Style x:Key="Plan.HeadStatus" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="12,0,0,0"/></Style>
  <!-- 문서: 칸(Plan.Slot) 하나 = 보는 단추(Plan.Cell) 또는 고치는 칸(Plan.Editor). 표 선은 줄(Plan.RowLine)의 위 선과 칸의 왼쪽 선이다 -->
  <Style x:Key="Plan.Paper" TargetType="Grid"><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Plan.Flow" TargetType="StackPanel"><Setter Property="Margin" Value="24,0,12,56"/></Style>
  <Style x:Key="Plan.Over" TargetType="Canvas"><Setter Property="Margin" Value="24,0,12,56"/></Style>
  <Style x:Key="Plan.NoSteps" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="Margin" Value="0,12"/></Style>
  <Style x:Key="Plan.Frame" TargetType="Border"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{StaticResource Doc.Frame}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Margin" Value="0,0,0,4"/></Style>
  <Style x:Key="Plan.RowLine" TargetType="Border"><Setter Property="BorderBrush" Value="{StaticResource Doc.Line}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <Style x:Key="Plan.Slot" TargetType="Border"><Setter Property="BorderBrush" Value="{StaticResource Doc.Line}"/><Setter Property="BorderThickness" Value="1,0,0,0"/></Style>
  <Style x:Key="Plan.Label" TargetType="Border"><Setter Property="Background" Value="{StaticResource Doc.Label}"/><Setter Property="BorderBrush" Value="{StaticResource Doc.Line}"/><Setter Property="MinHeight" Value="30"/></Style>
  <Style x:Key="Plan.LabelSide" TargetType="Border" BasedOn="{StaticResource Plan.Label}"><Setter Property="BorderThickness" Value="1,0,0,0"/></Style>
  <Style x:Key="Plan.LabelPlain" TargetType="Border" BasedOn="{StaticResource Plan.Label}"><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Plan.StepHead" TargetType="Border" BasedOn="{StaticResource Plan.Label}"><Setter Property="Background" Value="{StaticResource Doc.StepHead}"/></Style>
  <Style x:Key="Plan.StepHeadSide" TargetType="Border" BasedOn="{StaticResource Plan.StepHead}"><Setter Property="BorderThickness" Value="1,0,0,0"/></Style>
  <Style x:Key="Plan.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/><Setter Property="LineStackingStrategy" Value="BlockLineHeight"/></Style>
  <Style x:Key="Plan.Code" TargetType="TextBlock" BasedOn="{StaticResource Plan.Text}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/><Setter Property="LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/></Style>
  <Style x:Key="Plan.StepName" TargetType="TextBlock" BasedOn="{StaticResource Plan.Text}"><Setter Property="Foreground" Value="{StaticResource Doc.StepName}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/></Style>
  <Style x:Key="Plan.LabelText" TargetType="TextBlock" BasedOn="{StaticResource Plan.Text}"><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="TextAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="0,5"/></Style>
  <Style x:Key="Plan.LabelTextPlain" TargetType="TextBlock" BasedOn="{StaticResource Plan.LabelText}"><Setter Property="FontWeight" Value="{DynamicResource F.Body.Weight}"/></Style>
  <Style x:Key="Plan.PaperTitle" TargetType="TextBlock" BasedOn="{StaticResource Plan.Text}"><Setter Property="FontSize" Value="{DynamicResource F.Display}"/><Setter Property="LineHeight" Value="{DynamicResource F.Display.LineHeight}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="6,8"/></Style>
  <Style x:Key="Plan.SectionTitle" TargetType="TextBlock" BasedOn="{StaticResource T.H2}"><Setter Property="Margin" Value="0,8,0,6"/></Style>
  <!-- 자리표 · 빈칸의 바탕. 글자 바탕만 칠한다(인라인 코드와 같음) -->
  <!-- 찾은 자리: 옅은 바탕. 지금 자리는 진한 바탕 + 밑줄(색만으로 구별하지 않게) -->
  <Style x:Key="Plan.Run.Found" TargetType="Run"><Setter Property="Background" Value="{StaticResource Doc.Found}"/><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/></Style>
  <Style x:Key="Plan.Run.FoundNow" TargetType="Run"><Setter Property="Background" Value="{StaticResource Doc.FoundNow}"/><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/><Setter Property="TextDecorations" Value="Underline"/></Style>
  <Style x:Key="Plan.Run.Chip" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/></Style>
  <Style x:Key="Plan.Run.Blank" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></Style>
  <Style x:Key="Plan.Run.Site" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Status.Neutral.Bg}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Neutral.Text}"/></Style>
  <Style x:Key="Plan.Run.Bad" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Status.Error.Bg}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <Style x:Key="Plan.Mark.Chip" TargetType="Border"><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Small}"/><Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/></Style>
  <Style x:Key="Plan.Mark.Blank" TargetType="Border" BasedOn="{StaticResource Plan.Mark.Chip}"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/></Style>
  <Style x:Key="Plan.Mark.Site" TargetType="Border" BasedOn="{StaticResource Plan.Mark.Chip}"><Setter Property="Background" Value="{DynamicResource B.Status.Neutral.Bg}"/></Style>
  <Style x:Key="Plan.Mark.Bad" TargetType="Border" BasedOn="{StaticResource Plan.Mark.Chip}"><Setter Property="Background" Value="{DynamicResource B.Status.Error.Bg}"/></Style>
  <Style x:Key="Plan.Cell" TargetType="Button">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/>
    <Setter Property="Background" Value="Transparent"/><Setter Property="Padding" Value="6,5"/><Setter Property="MinHeight" Value="30"/><Setter Property="Cursor" Value="IBeam"/>
    <Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}" RecognizesAccessKey="False"/></Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Plan.CellInline" TargetType="Button" BasedOn="{StaticResource Plan.Cell}"><Setter Property="Padding" Value="2,0"/><Setter Property="MinHeight" Value="20"/><Setter Property="MinWidth" Value="24"/></Style>
  <!-- 읽기 전용 계획서: 누를 수 없으므로 올림 바탕 · 손 모양 · 포커스가 없다 -->
  <Style x:Key="Plan.CellLocked" TargetType="Button" BasedOn="{StaticResource Plan.Cell}"><Setter Property="Cursor" Value="Arrow"/><Setter Property="Focusable" Value="False"/><Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="Transparent"/></Trigger></Style.Triggers></Style>
  <Style x:Key="Plan.CellInlineLocked" TargetType="Button" BasedOn="{StaticResource Plan.CellLocked}"><Setter Property="Padding" Value="2,0"/><Setter Property="MinHeight" Value="20"/><Setter Property="MinWidth" Value="24"/></Style>
  <Style x:Key="Plan.KindText" TargetType="TextBlock" BasedOn="{StaticResource Plan.Text}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Plan.KindGlyph" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/><Setter Property="Margin" Value="0,0,4,0"/></Style>
  <Style x:Key="Plan.Kind" TargetType="ToggleButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/><Setter Property="Background" Value="Transparent"/>
    <Setter Property="MinHeight" Value="20"/><Setter Property="Padding" Value="2,0"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/><Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton"><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="False"/></Border></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="Transparent"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 고른 단계(단계 추가가 들어갈 자리). 오른쪽이 확인이어도 표에서 보인다 -->
  <Style x:Key="Plan.StepMark" TargetType="Border"><Setter Property="Width" Value="3"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="IsHitTestVisible" Value="False"/><Setter Property="Visibility" Value="Collapsed"/></Style>
  <Style x:Key="Plan.StepNo" TargetType="Button" BasedOn="{StaticResource Plan.Cell}">
    <Setter Property="Background" Value="{StaticResource Doc.StepNo}"/><Setter Property="Cursor" Value="Arrow"/><Setter Property="Padding" Value="0"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Plan.StepNoLocked" TargetType="Button" BasedOn="{StaticResource Plan.CellLocked}"><Setter Property="Background" Value="{StaticResource Doc.StepNo}"/><Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{StaticResource Doc.StepNo}"/></Trigger></Style.Triggers></Style>
  <Style x:Key="Plan.PhaseGlyph" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="8"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="Margin" Value="0,0,-6,0"/></Style>
  <Style x:Key="Plan.Phase" TargetType="Button" BasedOn="{StaticResource Plan.Cell}">
    <Setter Property="Cursor" Value="Hand"/><Setter Property="Padding" Value="4,0"/><Setter Property="MinHeight" Value="20"/><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <!-- 올리거나 포커스를 주면 바탕과 펼침 표시가 보인다. 표시는 자리를 차지하지 않는다(글이 움직이지 않게 바탕만 오른쪽으로 넓다) -->
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Grid>
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Margin="0,0,-8,0"/>
      <Border Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/></Border>
      <TextBlock x:Name="Chevron" Text="&#xE70D;" Style="{StaticResource Plan.PhaseGlyph}" Visibility="Hidden"/>
    </Grid><ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Chevron" Property="Visibility" Value="Visible"/></Trigger><Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Chevron" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Plan.PhaseLocked" TargetType="Button" BasedOn="{StaticResource Plan.Phase}"><Setter Property="Cursor" Value="Arrow"/><Setter Property="Focusable" Value="False"/><Setter Property="IsHitTestVisible" Value="False"/></Style>
  <DataTemplate x:Key="Plan.SignTable">
    <Border Style="{DynamicResource Plan.Frame}">
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="{DynamicResource Plan.Col.Sign}"/><ColumnDefinition Width="{DynamicResource Plan.Col.Sign}"/></Grid.ColumnDefinitions>
        <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
        <TextBlock Grid.RowSpan="2" Text="작업계획서" Style="{DynamicResource Plan.PaperTitle}"/>
        <Border Grid.Column="1" Style="{DynamicResource Plan.LabelSide}"><TextBlock Text="담당자" Style="{DynamicResource Plan.LabelText}"/></Border>
        <Border Grid.Column="2" Style="{DynamicResource Plan.LabelSide}"><TextBlock Text="PM" Style="{DynamicResource Plan.LabelText}"/></Border>
        <Border Grid.Row="1" Grid.Column="1" Style="{DynamicResource Plan.Slot}" BorderThickness="1,1,0,0" MinHeight="30"/>
        <Border Grid.Row="1" Grid.Column="2" Style="{DynamicResource Plan.Slot}" BorderThickness="1,1,0,0"/>
      </Grid>
    </Border>
  </DataTemplate>
  <DataTemplate x:Key="Plan.Row4">
    <Border x:Name="Line" Style="{DynamicResource Plan.RowLine}">
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="{DynamicResource Plan.Col.Label}"/><ColumnDefinition Width="*"/><ColumnDefinition Width="{DynamicResource Plan.Col.Label}"/><ColumnDefinition Width="{DynamicResource Plan.Col.Side}"/></Grid.ColumnDefinitions>
        <Border Style="{DynamicResource Plan.Label}"><TextBlock x:Name="L1" Style="{DynamicResource Plan.LabelText}"/></Border>
        <Border x:Name="S1" Grid.Column="1" Style="{DynamicResource Plan.Slot}"/>
        <Border Grid.Column="2" Style="{DynamicResource Plan.LabelSide}"><TextBlock x:Name="L2" Style="{DynamicResource Plan.LabelText}"/></Border>
        <Border x:Name="S2" Grid.Column="3" Style="{DynamicResource Plan.Slot}"/>
      </Grid>
    </Border>
  </DataTemplate>
  <DataTemplate x:Key="Plan.Row2">
    <Border x:Name="Line" Style="{DynamicResource Plan.RowLine}">
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="{DynamicResource Plan.Col.Label}"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
        <Border Style="{DynamicResource Plan.LabelPlain}"><TextBlock x:Name="L1" Style="{DynamicResource Plan.LabelTextPlain}"/></Border>
        <Border x:Name="S1" Grid.Column="1" Style="{DynamicResource Plan.Slot}"/>
      </Grid>
    </Border>
  </DataTemplate>
  <DataTemplate x:Key="Plan.KindRow">
    <WrapPanel Margin="4,5" VerticalAlignment="Center">
      <ToggleButton x:Name="K1" Style="{DynamicResource Plan.Kind}"/><ToggleButton x:Name="K2" Style="{DynamicResource Plan.Kind}"/><ToggleButton x:Name="K3" Style="{DynamicResource Plan.Kind}" Margin="0,0,4,0"/>
      <Border x:Name="KindSlot"/>
      <TextBlock Text="/" Style="{DynamicResource Plan.KindText}" Margin="8,0,12,0"/><TextBlock Text="작업 번호:" Style="{DynamicResource Plan.KindText}" Margin="0,0,4,0"/><Border x:Name="NumberSlot"/>
      <TextBlock Text="/" Style="{DynamicResource Plan.KindText}" Margin="8,0,12,0"/><TextBlock Text="계획" Style="{DynamicResource Plan.KindText}" Margin="0,0,4,0"/><Border x:Name="VersionSlot"/>
    </WrapPanel>
  </DataTemplate>
  <DataTemplate x:Key="Plan.StepHeadRow">
    <Grid>
      <Grid.ColumnDefinitions><ColumnDefinition Width="{DynamicResource Plan.Col.Step}"/><ColumnDefinition Width="{DynamicResource Plan.Col.Time}"/><ColumnDefinition Width="*"/><ColumnDefinition Width="{DynamicResource Plan.Col.Who}"/></Grid.ColumnDefinitions>
      <Border Style="{DynamicResource Plan.StepHead}"><TextBlock Text="단계" Style="{DynamicResource Plan.LabelText}"/></Border>
      <Border Grid.Column="1" Style="{DynamicResource Plan.StepHeadSide}"><TextBlock Style="{DynamicResource Plan.LabelText}"><Run Text="예정 구간"/><LineBreak/><Run Text="소요"/></TextBlock></Border>
      <Border Grid.Column="2" Style="{DynamicResource Plan.StepHeadSide}"><TextBlock Text="상세 작업 내용 및 정상 확인" Style="{DynamicResource Plan.LabelText}"/></Border>
      <Border Grid.Column="3" Style="{DynamicResource Plan.StepHeadSide}"><TextBlock Text="담당" Style="{DynamicResource Plan.LabelText}"/></Border>
    </Grid>
  </DataTemplate>
  <DataTemplate x:Key="Plan.StepRow">
    <Border Style="{DynamicResource Plan.RowLine}">
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="{DynamicResource Plan.Col.Step}"/><ColumnDefinition Width="{DynamicResource Plan.Col.Time}"/><ColumnDefinition Width="*"/><ColumnDefinition Width="{DynamicResource Plan.Col.Who}"/></Grid.ColumnDefinitions>
        <Button x:Name="No" Style="{DynamicResource Plan.StepNo}"/>
        <Border x:Name="Mark" Style="{DynamicResource Plan.StepMark}"/>
        <StackPanel VerticalAlignment="Center" Margin="0,5">
          <TextBlock x:Name="Number" Style="{DynamicResource Plan.Text}" TextAlignment="Center" IsHitTestVisible="False"/>
          <Button x:Name="Phase" Style="{DynamicResource Plan.Phase}"/>
        </StackPanel>
        <Border x:Name="Time" Grid.Column="1" Style="{DynamicResource Plan.Slot}"/>
        <Border x:Name="Body" Grid.Column="2" Style="{DynamicResource Plan.Slot}"/>
        <Border x:Name="Who" Grid.Column="3" Style="{DynamicResource Plan.Slot}"/>
      </Grid>
    </Border>
  </DataTemplate>
  <!-- 고치는 칸: 자리표 바탕(Marks)은 글 뒤의 같은 자리에 그린다. 글 시작은 보는 칸과 같다(글 상자 안쪽 2 + 4) -->
  <Style x:Key="Plan.Box" TargetType="TextBox" BasedOn="{StaticResource Memo.Island}">
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/><Setter Property="CaretBrush" Value="{StaticResource Doc.Ink}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Body.LineHeight}"/><Setter Property="Padding" Value="4,5"/><Setter Property="MinHeight" Value="30"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="AcceptsTab" Value="False"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox"><Border Background="{TemplateBinding Background}"><ScrollViewer x:Name="PART_ContentHost" Focusable="False" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/></Border></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Plan.BoxOne" TargetType="TextBox" BasedOn="{StaticResource Plan.Box}"><Setter Property="AcceptsReturn" Value="False"/></Style>
  <Style x:Key="Plan.BoxInline" TargetType="TextBox" BasedOn="{StaticResource Plan.BoxOne}"><Setter Property="Padding" Value="0"/><Setter Property="MinHeight" Value="20"/><Setter Property="MinWidth" Value="72"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Plan.EditFrame" TargetType="Border"><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/></Style>
  <Style x:Key="Plan.EditFrame.Error" TargetType="Border"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Status.Error.Icon}"/><Setter Property="BorderThickness" Value="2"/></Style>
  <!-- 다음에 열 글 칸을 미리 두는 자리. 보이지 않고 누르기 · Tab도 닿지 않지만 배치는 된다(배치된 글 칸이라야 입력기가 바로 붙는다) -->
  <Style x:Key="Plan.Spare" TargetType="Canvas"><Setter Property="Width" Value="0"/><Setter Property="Height" Value="0"/><Setter Property="Opacity" Value="0"/><Setter Property="ClipToBounds" Value="True"/><Setter Property="IsHitTestVisible" Value="False"/><Setter Property="KeyboardNavigation.TabNavigation" Value="None"/><Setter Property="KeyboardNavigation.ControlTabNavigation" Value="None"/><Setter Property="KeyboardNavigation.DirectionalNavigation" Value="None"/></Style>
  <!-- 고치는 칸이 비었을 때의 예시 글자. 글을 치면(조합 중 포함) 사라진다. 글이 아니라 저장 · 문서에 들어가지 않는다 -->
  <Style x:Key="Plan.Hint" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    <Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="6,0"/><Setter Property="IsHitTestVisible" Value="False"/><Setter Property="Visibility" Value="Collapsed"/>
    <Style.Triggers><DataTrigger Binding="{Binding Text.Length, ElementName=Box}" Value="0"><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers>
  </Style>
  <DataTemplate x:Key="Plan.Editor">
    <Grid>
      <Border x:Name="Frame" Style="{DynamicResource Plan.EditFrame}"/>
      <Canvas x:Name="Marks" IsHitTestVisible="False"/>
      <TextBox x:Name="Box" Style="{DynamicResource Plan.Box}"/>
      <TextBlock x:Name="Hint" Style="{StaticResource Plan.Hint}"/>
    </Grid>
  </DataTemplate>
  <!-- 작업 일자: 글 + 요일, 오른쪽에 오류(아이콘 + 한 줄) · 달력. 오류도 같은 줄이라 표가 밀리지 않는다 -->
  <Style x:Key="Plan.DateError" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="Margin" Value="4,0,0,0"/></Style>
  <Style x:Key="Plan.DateButton" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Width" Value="24"/><Setter Property="Height" Value="24"/><Setter Property="Margin" Value="4,0,4,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Plan.DateGlyph" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Body}"/></Style>
  <Style x:Key="Plan.DateWeekday" TargetType="TextBlock" BasedOn="{StaticResource Plan.Text}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <DataTemplate x:Key="Plan.DateEditor">
    <Grid>
      <Border x:Name="Frame" Style="{DynamicResource Plan.EditFrame}"/>
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
        <TextBox x:Name="Box" Style="{DynamicResource Plan.BoxOne}" TextWrapping="NoWrap" MaxWidth="160"/>
        <TextBlock x:Name="Hint" Grid.ColumnSpan="3" Style="{StaticResource Plan.Hint}"/>
        <TextBlock x:Name="Weekday" Grid.Column="1" Style="{DynamicResource Plan.DateWeekday}"/>
        <DockPanel x:Name="Side" Grid.Column="2" HorizontalAlignment="Right" VerticalAlignment="Center" Visibility="Collapsed" Margin="8,0,0,0">
          <TextBlock DockPanel.Dock="Left" Text="&#xEB90;" Style="{DynamicResource Plan.StateIcon}"/><TextBlock x:Name="Error" Style="{DynamicResource Plan.DateError}"/>
        </DockPanel>
        <Button x:Name="Pick" Grid.Column="3" Style="{DynamicResource Plan.DateButton}" ToolTip="달력에서 고르기 (F4)" AutomationProperties.Name="달력에서 고르기"><TextBlock Text="&#xE787;" Style="{DynamicResource Plan.DateGlyph}"/></Button>
      </Grid>
      <Popup x:Name="Picker" StaysOpen="False" AllowsTransparency="True" Placement="Bottom" PopupAnimation="None"/>
    </Grid>
  </DataTemplate>
  <DataTemplate x:Key="Plan.DateView">
    <Grid>
      <Button x:Name="View" Style="{DynamicResource Plan.Cell}"><TextBlock x:Name="Text" Style="{DynamicResource Plan.Text}" TextWrapping="NoWrap"/></Button>
      <Border x:Name="Frame" Style="{DynamicResource Plan.EditFrame.Error}" Background="Transparent" IsHitTestVisible="False" Visibility="Collapsed"/>
      <StackPanel x:Name="Side" Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center" IsHitTestVisible="False" Visibility="Collapsed" Margin="0,0,10,0">
        <TextBlock Text="&#xEB90;" Style="{DynamicResource Plan.StateIcon}"/><TextBlock x:Name="Error" Style="{DynamicResource Plan.DateError}"/>
      </StackPanel>
    </Grid>
  </DataTemplate>
  <!-- 단계 다루기: 왼쪽 여백의 손잡이 · 줄 사이 + · 넣을 자리 선. 문서 위 캔버스에 하나씩만 두고 옮겨 다닌다 -->
  <Style x:Key="Plan.Grip" TargetType="Thumb">
    <Setter Property="Width" Value="20"/><Setter Property="Height" Value="28"/><Setter Property="Cursor" Value="SizeNS"/><Setter Property="Focusable" Value="False"/><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Thumb">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}">
        <UniformGrid Columns="2" Rows="3" Width="12" Height="18" HorizontalAlignment="Center" VerticalAlignment="Center">
          <Ellipse Width="3" Height="3" Fill="{DynamicResource B.Text.Secondary}"/><Ellipse Width="3" Height="3" Fill="{DynamicResource B.Text.Secondary}"/><Ellipse Width="3" Height="3" Fill="{DynamicResource B.Text.Secondary}"/>
          <Ellipse Width="3" Height="3" Fill="{DynamicResource B.Text.Secondary}"/><Ellipse Width="3" Height="3" Fill="{DynamicResource B.Text.Secondary}"/><Ellipse Width="3" Height="3" Fill="{DynamicResource B.Text.Secondary}"/>
        </UniformGrid>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger><Trigger Property="IsDragging" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Plan.Plus" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="24"/><Setter Property="Height" Value="24"/><Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Content" Value="&#xE710;"/><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/><Setter Property="Focusable" Value="False"/><Setter Property="ClickMode" Value="Press"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Plan.InsertLine" TargetType="Border"><Setter Property="Height" Value="2"/><Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="IsHitTestVisible" Value="False"/></Style>
  <!-- @ 메뉴: 메뉴(7절)와 같은 줄. 오른쪽에 단계 번호 · 넣을 값. 첫 고정 항목 위에 구분선 -->
  <Style x:Key="Plan.Suggest" TargetType="Border" BasedOn="{StaticResource Memo.Suggest}"><Setter Property="MinWidth" Value="300"/></Style>
  <DataTemplate x:Key="Plan.SuggestItem">
    <DockPanel><TextBlock DockPanel.Dock="Right" Text="{Binding Note}" Style="{DynamicResource T.CaptionMuted}" Margin="12,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap"/><TextBlock Text="{Binding Label}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/></DockPanel>
  </DataTemplate>
  <Style x:Key="Plan.SuggestRow" TargetType="ListBoxItem">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="Padding" Value="12,0"/><Setter Property="Background" Value="Transparent"/><Setter Property="Focusable" Value="False"/><Setter Property="Cursor" Value="Hand"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/>
    <Setter Property="AutomationProperties.Name" Value="{Binding Label}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
      <StackPanel><Border x:Name="Line" Height="1" Margin="8,4" Background="{DynamicResource B.Border.Muted}" Visibility="Collapsed"/>
        <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" MinHeight="{TemplateBinding MinHeight}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center"/></Border></StackPanel>
      <ControlTemplate.Triggers><DataTrigger Binding="{Binding Line}" Value="True"><Setter TargetName="Line" Property="Visibility" Value="Visible"/></DataTrigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger><Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Plan.SuggestList" TargetType="ListBox" BasedOn="{StaticResource List}"><Setter Property="ItemContainerStyle" Value="{StaticResource Plan.SuggestRow}"/><Setter Property="ItemTemplate" Value="{StaticResource Plan.SuggestItem}"/><Setter Property="MaxHeight" Value="336"/></Style>
  <Style x:Key="Plan.SideTabs" TargetType="Border" BasedOn="{StaticResource Page.Switch}"><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <Style x:Key="Plan.SideTab" TargetType="RadioButton" BasedOn="{StaticResource Page.SwitchItem}"><Setter Property="ContentTemplate" Value="{x:Null}"/></Style>
  <Style x:Key="Plan.SideTabCount" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="6,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Plan.Checks" TargetType="StackPanel"><Setter Property="Margin" Value="16,0,16,16"/></Style>
  <Style x:Key="Plan.CheckLine" TargetType="Border"><Setter Property="Height" Value="1"/><Setter Property="Margin" Value="0,8"/><Setter Property="Background" Value="{DynamicResource B.Border.Muted}"/></Style>
  <Style x:Key="Plan.CheckHead" TargetType="DockPanel"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/></Style>
  <Style x:Key="Plan.CheckIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Success.Icon}"/></Style>
  <Style x:Key="Plan.CheckIcon.warning" TargetType="TextBlock" BasedOn="{StaticResource Plan.CheckIcon}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Warning.Icon}"/></Style>
  <Style x:Key="Plan.CheckIcon.error" TargetType="TextBlock" BasedOn="{StaticResource Plan.CheckIcon}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Icon}"/></Style>
  <Style x:Key="Plan.CheckTitle" TargetType="TextBlock" BasedOn="{StaticResource T.H2}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Plan.CheckCount" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <Style x:Key="Plan.CheckNote" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="22,6,0,6"/></Style>
  <Style x:Key="Plan.CheckRow" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="14,0,-8,0"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border></ControlTemplate></Setter.Value></Setter>
  </Style>
  <DataTemplate x:Key="Plan.CheckRowBody">
    <Grid>
      <Button x:Name="Row" Style="{DynamicResource Plan.CheckRow}">
        <DockPanel><TextBlock x:Name="Place" DockPanel.Dock="Left" Style="{DynamicResource T.CaptionMuted}" MinWidth="48" VerticalAlignment="Center" TextWrapping="NoWrap"/><TextBlock x:Name="Text" Style="{DynamicResource T.Body}" Margin="8,0,0,0" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/></DockPanel>
      </Button>
      <Button x:Name="Allow" Style="{DynamicResource Plan.CheckAllow}" Content="괜찮음"/>
    </Grid>
  </DataTemplate>
  <!-- 줄에 올리거나 줄 · 이 단추에 포커스가 있을 때만 보인다. 자리를 잡아 두어 나타날 때 줄이 흔들리지 않는다 -->
  <Style x:Key="Plan.CheckAllow" TargetType="Button" BasedOn="{StaticResource Btn.Link}">
    <Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="Margin" Value="0,0,-8,0"/><Setter Property="Padding" Value="8,0"/><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/><Setter Property="Opacity" Value="0"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=Grid}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
      <DataTrigger Binding="{Binding IsKeyboardFocusWithin, RelativeSource={RelativeSource AncestorType=Grid}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Plan.CheckAll" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Margin" Value="22,4,0,4"/></Style>
  <Style x:Key="Plan.CheckMore" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="14,0,0,0"/></Style>
  <Style x:Key="Plan.BuildTitle" TargetType="TextBlock" BasedOn="{StaticResource Plan.CheckTitle}"><Setter Property="Margin" Value="0,6"/></Style>
  <Style x:Key="Plan.BuildRow" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Row2}"/><Setter Property="Margin" Value="-12,0"/><Setter Property="Padding" Value="12,6"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Plan.Outline" TargetType="ListBox" BasedOn="{StaticResource List}"><Setter Property="Margin" Value="8,0,8,8"/><Setter Property="ItemContainerStyle" Value="{DynamicResource Plan.OutlineRow}"/><Setter Property="ItemTemplate" Value="{DynamicResource Plan.OutlineItem}"/></Style>
  <Style x:Key="Plan.OutlineRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Padding" Value="8,0"/><Setter Property="BorderThickness" Value="0"/><Setter Property="AutomationProperties.Name" Value="{Binding Name}"/>
    <Style.Triggers><DataTrigger Binding="{Binding IsHead}" Value="True"><Setter Property="IsEnabled" Value="False"/><Setter Property="Background" Value="Transparent"/><Setter Property="Cursor" Value="Arrow"/></DataTrigger></Style.Triggers>
  </Style>
  <DataTemplate x:Key="Plan.OutlineItem">
    <Grid>
      <TextBlock x:Name="HeadText" Text="{Binding Title}" Style="{DynamicResource T.CaptionMuted}" Margin="4,0,0,0" VerticalAlignment="Center" Visibility="Collapsed"/>
      <DockPanel x:Name="BodyPanel"><TextBlock DockPanel.Dock="Left" Text="{Binding Number}" Style="{DynamicResource T.CaptionMuted}" MinWidth="20" TextAlignment="Right" VerticalAlignment="Center"/><TextBlock x:Name="TitleText" Text="{Binding Title}" Style="{DynamicResource T.Body}" Margin="8,0,0,0" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center" ToolTip="{Binding Title}"/></DockPanel>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding IsHead}" Value="True"><Setter TargetName="HeadText" Property="Visibility" Value="Visible"/><Setter TargetName="BodyPanel" Property="Visibility" Value="Collapsed"/></DataTrigger>
      <DataTrigger Binding="{Binding Faint}" Value="True"><Setter TargetName="TitleText" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
</ResourceDictionary>
'@
    Ledger = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">
  <!-- 스크롤 막대 자리 12를 늘 비워 두는 목록: 줄 수가 바뀌어 막대가 생기고 없어져도 오른쪽 끝의 숫자와 단추가 움직이지 않는다 -->
  <Style x:Key="List.Steady" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/><Setter Property="VirtualizingPanel.ScrollUnit" Value="Pixel"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBox">
      <ScrollViewer x:Name="Scroll" Focusable="False" CanContentScroll="True" Padding="0,0,12,0" HorizontalScrollBarVisibility="Disabled" VerticalScrollBarVisibility="Auto"><ItemsPresenter/></ScrollViewer>
      <ControlTemplate.Triggers><DataTrigger Binding="{Binding ComputedVerticalScrollBarVisibility, ElementName=Scroll}" Value="Visible"><Setter TargetName="Scroll" Property="Padding" Value="0"/></DataTrigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>

  <!-- 공유폴더 대장(디자인 8절). 왼쪽 목록: 도메인 이름 줄(접기 + 가져오기)과 공유폴더 줄을 한 목록에 섞는다 -->
  <Style x:Key="Share.Fold" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="MinHeight" Value="0"/><Setter Property="Padding" Value="3,0,6,0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid Background="Transparent"><Border Margin="0,6,0,2" Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border></Grid>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Share.Fetch" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Width" Value="24"/><Setter Property="Height" Value="24"/><Setter Property="Margin" Value="4,0,7,2"/><Setter Property="VerticalAlignment" Value="Bottom"/></Style>
  <DataTemplate x:Key="Share.Head">
    <DockPanel Height="{DynamicResource F.Height.Control}">
      <Button x:Name="Fetch" DockPanel.Dock="Right" Style="{DynamicResource Share.Fetch}" Tag="fetch" ToolTip="{Binding FetchTip}" AutomationProperties.Name="{Binding FetchName}"><TextBlock Style="{DynamicResource T.Icon}" FontSize="14" Text="&#xE895;"/></Button>
      <Button x:Name="Fold" Style="{DynamicResource Share.Fold}" Tag="fold" AutomationProperties.Name="{Binding Name}">
        <DockPanel>
          <TextBlock x:Name="Mark" DockPanel.Dock="Left" Style="{DynamicResource T.Icon}" FontSize="10" Width="10" Margin="0,0,3,0" Foreground="{DynamicResource B.Text.Secondary}" Text="&#xE70D;"/>
          <TextBlock x:Name="Count" DockPanel.Dock="Right" Style="{DynamicResource T.CaptionMuted}" Typography.NumeralAlignment="Tabular" VerticalAlignment="Center" Margin="6,0,0,0" Text="{Binding Count}" Visibility="Collapsed"/>
          <TextBlock DockPanel.Dock="Left" Style="{DynamicResource T.CaptionMuted}" VerticalAlignment="Center" TextWrapping="NoWrap" Text="{Binding Title}"/>
          <TextBlock Style="{DynamicResource T.CaptionMuted}" VerticalAlignment="Center" Margin="6,0,0,0" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding Sub}"/>
        </DockPanel>
      </Button>
    </DockPanel>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Shut}" Value="True"><Setter TargetName="Mark" Property="Text" Value="&#xE76C;"/><Setter TargetName="Count" Property="Visibility" Value="Visible"/></DataTrigger>
      <DataTrigger Binding="{Binding Count}" Value="0"><Setter TargetName="Mark" Property="Visibility" Value="Hidden"/><Setter TargetName="Count" Property="Visibility" Value="Collapsed"/><Setter TargetName="Fold" Property="IsEnabled" Value="False"/></DataTrigger>
      <DataTrigger Binding="{Binding Here}" Value="True"><Setter TargetName="Fold" Property="Background" Value="{DynamicResource B.Bg.Selected}"/></DataTrigger>
      <DataTrigger Binding="{Binding Domain}" Value=""><Setter TargetName="Fetch" Property="Visibility" Value="Hidden"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <DataTemplate x:Key="Share.Item">
    <DockPanel>
      <TextBlock DockPanel.Dock="Right" Style="{DynamicResource T.CaptionMuted}" Typography.NumeralAlignment="Tabular" VerticalAlignment="Center" Margin="4,0,0,0" Text="{Binding Usage}"/>
      <TextBlock x:Name="Warn" DockPanel.Dock="Right" Style="{DynamicResource T.Icon}" FontSize="12" Foreground="{DynamicResource B.Status.Warning.Icon}" Text="&#xE814;" Margin="8,0,0,0" Visibility="Collapsed"/>
      <TextBlock Style="{DynamicResource T.Body}" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding Title}"/>
    </DockPanel>
    <DataTemplate.Triggers><DataTrigger Binding="{Binding Warn}" Value="True"><Setter TargetName="Warn" Property="Visibility" Value="Visible"/></DataTrigger></DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Share.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="AutomationProperties.Name" Value="{Binding Name}"/><Setter Property="ToolTip" Value="{Binding Tip}"/><Setter Property="ContentTemplate" Value="{StaticResource Share.Item}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
      <Grid><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
        <Border x:Name="Bar" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed"/></Grid>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="Bar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><DataTrigger Binding="{Binding IsHead}" Value="True">
      <Setter Property="ContentTemplate" Value="{StaticResource Share.Head}"/><Setter Property="Focusable" Value="False"/><Setter Property="Background" Value="Transparent"/><Setter Property="Margin" Value="0"/><Setter Property="Padding" Value="0"/><Setter Property="Cursor" Value="Arrow"/>
    </DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Share.List" TargetType="ListBox" BasedOn="{StaticResource List.Steady}"><Setter Property="Margin" Value="4,4,0,8"/><Setter Property="ItemContainerStyle" Value="{StaticResource Share.Row}"/></Style>
  <Style x:Key="Share.FindRow" TargetType="DockPanel"><Setter Property="Margin" Value="12,0,8,0"/></Style>

  <!-- 머리와 정보: 누르면 복사하는 값. Share.Copy는 아이콘이 늘 보이고 Share.CopyValue는 올렸을 때 보인다. 복사하면 2초 동안 체크(ItemStatus) -->
  <Style x:Key="Share.Copy" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="MinHeight" Value="24"/><Setter Property="Padding" Value="6,0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><DockPanel>
        <TextBlock x:Name="Mark" DockPanel.Dock="Right" Text="&#xE8C8;" FontFamily="{DynamicResource Font.Icon}" FontSize="14" Margin="8,0,0,0" VerticalAlignment="Center"/>
        <TextBlock Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" LineHeight="{DynamicResource F.Body.LineHeight}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
      </DockPanel></Border>
      <ControlTemplate.Triggers><Trigger Property="AutomationProperties.ItemStatus" Value="복사함"><Setter TargetName="Mark" Property="Text" Value="&#xE73E;"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Share.CopyValue" TargetType="Button" BasedOn="{StaticResource Share.Copy}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="MinHeight" Value="20"/><Setter Property="Margin" Value="-6,0"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><DockPanel>
        <TextBlock x:Name="Mark" DockPanel.Dock="Right" Text="&#xE8C8;" FontFamily="{DynamicResource Font.Icon}" FontSize="14" Margin="8,0,0,0" VerticalAlignment="Center" Visibility="Hidden"/>
        <TextBlock Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" LineHeight="{DynamicResource F.Body.LineHeight}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
      </DockPanel></Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="AutomationProperties.ItemStatus" Value="복사함"><Setter TargetName="Mark" Property="Visibility" Value="Visible"/><Setter TargetName="Mark" Property="Text" Value="&#xE73E;"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Share.Head.Row" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="24,0,16,0"/></Style>
  <!-- 권한 그룹 한 줄: 누르면 그 그룹의 구성원만. 고른 줄(.On)은 선택 바탕 + 막대 -->
  <Style x:Key="Share.Group" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="MinHeight" Value="36"/><Setter Property="Padding" Value="12,0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="0,0,0,1" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
        <Border Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{TemplateBinding Tag}"/></Grid>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Share.Group.On" TargetType="Button" BasedOn="{StaticResource Share.Group}">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="Tag" Value="{DynamicResource B.Accent}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger></Style.Triggers>
  </Style>
  <DataTemplate x:Key="Share.Group.Item">
    <Grid>
      <Grid.ColumnDefinitions><ColumnDefinition Width="Auto" MinWidth="64" SharedSizeGroup="ShareRight"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
      <TextBlock Style="{DynamicResource T.Body}" TextWrapping="NoWrap" Text="{Binding Label}"/>
      <TextBlock Grid.Column="1" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Margin="12,0" Text="{Binding Name}"/>
      <TextBlock Grid.Column="2" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" Typography.NumeralAlignment="Tabular" Text="{Binding CountText}"/>
    </Grid>
  </DataTemplate>
  <!-- 구성원 표. 줄 전체의 바탕은 비활성 계정(연회색)이 두 권한에 모두 속함(연노랑)보다 먼저이고, 고른 줄은 늘 선택 바탕 + 막대다. 뒤에 적은 것이 이긴다 -->
  <DataTemplate x:Key="Share.Member.Item">
    <Grid>
      <Grid.ColumnDefinitions><ColumnDefinition Width="13*"/><ColumnDefinition Width="13*"/><ColumnDefinition Width="17*"/><ColumnDefinition Width="88"/></Grid.ColumnDefinitions>
      <TextBlock x:Name="Main" Style="{DynamicResource Table.Cell}" Text="{Binding Name}"/>
      <TextBlock x:Name="Account" Grid.Column="1" Style="{DynamicResource Table.CellSub}" Text="{Binding Account}"/>
      <TextBlock x:Name="Dept" Grid.Column="2" Style="{DynamicResource Table.CellSub}" Text="{Binding Dept}"/>
      <TextBlock x:Name="Right" Grid.Column="3" Style="{DynamicResource Table.CellSub}" Text="읽기"/>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Right}" Value="w"><Setter TargetName="Right" Property="Text" Value="읽기/쓰기"/></DataTrigger>
      <MultiDataTrigger><MultiDataTrigger.Conditions><Condition Binding="{Binding Both}" Value="False"/><Condition Binding="{Binding Enabled}" Value="True"/></MultiDataTrigger.Conditions>
        <Setter TargetName="Main" Property="ToolTip" Value="{Binding Name}"/><Setter TargetName="Account" Property="ToolTip" Value="{Binding Account}"/><Setter TargetName="Dept" Property="ToolTip" Value="{Binding Dept}"/>
      </MultiDataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Share.Member.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="Padding" Value="0"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/><Setter Property="AutomationProperties.Name" Value="{Binding Name}"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding Both}" Value="True"><Setter Property="Background" Value="{DynamicResource B.Tint.Both.Row}"/><Setter Property="ToolTip" Value="읽기/쓰기, 읽기 두 그룹에 모두 속함"/><Setter Property="AutomationProperties.HelpText" Value="읽기/쓰기, 읽기 두 그룹에 모두 속함"/></DataTrigger>
      <MultiDataTrigger><MultiDataTrigger.Conditions><Condition Binding="{Binding Both}" Value="True"/><Condition Binding="{Binding IsMouseOver, RelativeSource={RelativeSource Self}}" Value="True"/></MultiDataTrigger.Conditions><Setter Property="Background" Value="{DynamicResource B.Tint.Both}"/></MultiDataTrigger>
      <DataTrigger Binding="{Binding Enabled}" Value="False"><Setter Property="Background" Value="{DynamicResource B.Tint.Off.Row}"/><Setter Property="ToolTip" Value="비활성 계정"/><Setter Property="AutomationProperties.HelpText" Value="비활성 계정"/></DataTrigger>
      <MultiDataTrigger><MultiDataTrigger.Conditions><Condition Binding="{Binding Both}" Value="True"/><Condition Binding="{Binding Enabled}" Value="False"/></MultiDataTrigger.Conditions>
        <Setter Property="ToolTip" Value="비활성 계정&#10;읽기/쓰기, 읽기 두 그룹에 모두 속함"/><Setter Property="AutomationProperties.HelpText" Value="비활성 계정, 읽기/쓰기와 읽기 두 그룹에 모두 속함"/></MultiDataTrigger>
      <MultiDataTrigger><MultiDataTrigger.Conditions><Condition Binding="{Binding Enabled}" Value="False"/><Condition Binding="{Binding IsMouseOver, RelativeSource={RelativeSource Self}}" Value="True"/></MultiDataTrigger.Conditions><Setter Property="Background" Value="{DynamicResource B.Tint.Off}"/></MultiDataTrigger>
      <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Share.Members" TargetType="ListBox" BasedOn="{StaticResource List.Steady}"><Setter Property="ItemContainerStyle" Value="{StaticResource Share.Member.Row}"/><Setter Property="ItemTemplate" Value="{StaticResource Share.Member.Item}"/></Style>
  <!-- 오른쪽: 정보, 용량, 비고, 변경 이력 또는 고른 구성원 -->
  <Style x:Key="Share.Side" TargetType="Border"><Setter Property="Width" Value="321"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="1,0,0,0"/></Style>
  <Style x:Key="Share.InfoLabel" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Width" Value="72"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Share.InfoRow" TargetType="DockPanel"><Setter Property="MinHeight" Value="28"/></Style>
  <!-- 글자 뒤만 칠하는 표시: 비활성, 두 권한에 모두 속함 -->
  <Style x:Key="Share.Tint" TargetType="Border" BasedOn="{StaticResource Tint.Due}"><Setter Property="Height" Value="20"/><Setter Property="Background" Value="{DynamicResource B.Tint.Both}"/></Style>
  <Style x:Key="Share.Tint.Off" TargetType="Border" BasedOn="{StaticResource Share.Tint}"><Setter Property="Background" Value="{DynamicResource B.Tint.Off}"/></Style>
  <Style x:Key="Share.Meter" TargetType="ProgressBar" BasedOn="{StaticResource Meter}"><Setter Property="Background" Value="{DynamicResource B.Border.Muted}"/><Setter Property="Margin" Value="0,6,0,8"/></Style>
  <Style x:Key="Share.Log" TargetType="Button" BasedOn="{StaticResource Fly.Item}"><Setter Property="MinHeight" Value="28"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="-8,0"/></Style>
  <Style x:Key="Share.Own" TargetType="Button" BasedOn="{StaticResource Fly.Item}"><Setter Property="Margin" Value="-12,0"/></Style>
  <Style x:Key="Share.Own.On" TargetType="Button" BasedOn="{StaticResource Fly.Item.On}"><Setter Property="Margin" Value="-12,0"/></Style>

  <!-- 바뀐 것 한 줄: 기호, 이름, 앞 → 뒤. 더한 줄과 뺀 줄만 바탕을 칠한다(기호가 함께 있다). 변경 이력이 쓴다 -->
  <Style x:Key="Diff.Op" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="TextAlignment" Value="Center"/></Style>
  <DataTemplate x:Key="Diff.Item">
    <Grid>
      <Border x:Name="Head" Height="{DynamicResource F.Height.Control}" BorderBrush="{DynamicResource B.Border.Muted}" BorderThickness="0,0,0,1" Visibility="Collapsed">
        <DockPanel><TextBlock DockPanel.Dock="Right" Style="{DynamicResource T.CaptionMuted}" VerticalAlignment="Center" Typography.NumeralAlignment="Tabular" Text="{Binding Note}"/><TextBlock Style="{DynamicResource T.Strong}" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding Label}"/></DockPanel>
      </Border>
      <Border x:Name="Line" MinHeight="28" Padding="0,4">
        <Grid>
          <Grid.ColumnDefinitions><ColumnDefinition Width="16"/><ColumnDefinition Width="128"/><ColumnDefinition/></Grid.ColumnDefinitions>
          <TextBlock x:Name="Op" Style="{DynamicResource Diff.Op}" Text="{Binding Op}"/>
          <TextBlock x:Name="Label" Grid.Column="1" Style="{DynamicResource T.Body}" Margin="8,0" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding Label}" ToolTip="{Binding Label}"/>
          <TextBlock Grid.Column="2" Style="{DynamicResource T.Body}"><Run x:Name="Was" Foreground="{DynamicResource B.Text.Tertiary}" Text="{Binding Before, Mode=OneWay}"/><Run Foreground="{DynamicResource B.Text.Tertiary}" Text="{Binding Arrow, Mode=OneWay}"/><Run Text="{Binding After, Mode=OneWay}"/></TextBlock>
        </Grid>
      </Border>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Head}" Value="True"><Setter TargetName="Head" Property="Visibility" Value="Visible"/><Setter TargetName="Line" Property="Visibility" Value="Collapsed"/></DataTrigger>
      <DataTrigger Binding="{Binding Op}" Value="+"><Setter TargetName="Line" Property="Background" Value="{DynamicResource B.Status.Success.Bg}"/><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/><Setter TargetName="Label" Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding Op}" Value="−"><Setter TargetName="Line" Property="Background" Value="{DynamicResource B.Status.Error.Bg}"/><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter TargetName="Label" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding Op}" Value="~"><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Diff.List" TargetType="ItemsControl" BasedOn="{StaticResource Fly.Checks}"><Setter Property="Focusable" Value="False"/><Setter Property="ItemTemplate" Value="{StaticResource Diff.Item}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ItemsControl"><ScrollViewer CanContentScroll="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False" Padding="20,8,16,12"><ItemsPresenter/></ScrollViewer></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Diff.Frame" TargetType="Border"><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/></Style>
  <Style x:Key="Diff.Left" TargetType="Border"><Setter Property="Width" Value="272"/><Setter Property="Padding" Value="4"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,1,0"/></Style>
  <!-- 이력 목록: 두 줄(제목, 때와 한 일). 맨 아래 최초 생성 줄에는 날짜 편집이 있다 -->
  <Style x:Key="Diff.LogRow" TargetType="ListBoxItem" BasedOn="{StaticResource Fly.Row}">
    <Setter Property="Focusable" Value="True"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Row2}"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="AutomationProperties.Name" Value="{Binding Title}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
      <Grid><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
        <Border x:Name="Bar" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed"/></Grid>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="Bar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Diff.Log" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="Padding" Value="0"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/><Setter Property="VirtualizingPanel.ScrollUnit" Value="Pixel"/><Setter Property="ItemContainerStyle" Value="{StaticResource Diff.LogRow}"/>
    <Setter Property="ItemTemplate"><Setter.Value><DataTemplate>
      <DockPanel>
        <Button x:Name="Edit" DockPanel.Dock="Right" Style="{DynamicResource Checklist.ActionLink}" Tag="born" Content="날짜 편집" Margin="8,0,-4,0" Visibility="Collapsed"/>
        <StackPanel><TextBlock Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding Title}"/>
          <TextBlock Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Typography.NumeralAlignment="Tabular" Text="{Binding Sub}"/></StackPanel>
      </DockPanel>
      <DataTemplate.Triggers><DataTrigger Binding="{Binding Born}" Value="True"><Setter TargetName="Edit" Property="Visibility" Value="Visible"/></DataTrigger>
        <MultiDataTrigger><MultiDataTrigger.Conditions><Condition Binding="{Binding Born}" Value="True"/><Condition Binding="{Binding IsSelected, RelativeSource={RelativeSource AncestorType=ListBoxItem}}" Value="True"/></MultiDataTrigger.Conditions><Setter TargetName="Edit" Property="Visibility" Value="Collapsed"/></MultiDataTrigger></DataTemplate.Triggers>
    </DataTemplate></Setter.Value></Setter>
  </Style>

  <!-- AD에서 가져오기: 명령어, 결과를 넣는 자리, 바뀌는 것. 줄은 종류(Kind)마다 틀과 높이가 정해져 있고 보이는 줄만 만든다. 켜고 끈 상태는 묶음이 같이 쓰는 State.Tag에 있다 -->
  <Style x:Key="Sync.Command" TargetType="RichTextBox">
    <Setter Property="IsReadOnly" Value="True"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="7,8"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/><Setter Property="VerticalScrollBarVisibility" Value="Disabled"/><Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RichTextBox"><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}"><ScrollViewer x:Name="PART_ContentHost" Focusable="False"/></Border></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 접힌 줄은 두 글자 들인다 -->
  <Style x:Key="Sync.CommandLine" TargetType="Paragraph"><Setter Property="Margin" Value="13,0,0,0"/><Setter Property="TextIndent" Value="-13"/><Setter Property="LineHeight" Value="{DynamicResource F.Caption.LineHeight}"/><Setter Property="TextAlignment" Value="Left"/></Style>
  <Style x:Key="Sync.Drop" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="1"/>
    <Style.Triggers><Trigger Property="Tag" Value="over"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Padding" Value="0"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Sync.Over" TargetType="Border"><Setter Property="Margin" Value="-4,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="IsHitTestVisible" Value="False"/><Setter Property="Visibility" Value="Collapsed"/></Style>
  <Style x:Key="Sync.Added" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/></Style>
  <Style x:Key="Sync.Removed" TargetType="TextBlock" BasedOn="{StaticResource Sync.Added}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <Style x:Key="Sync.Changed" TargetType="TextBlock" BasedOn="{StaticResource Sync.Added}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></Style>
  <!-- 줄 전체가 체크: 올리면 상자 선만 강조색 -->
  <Style x:Key="Sync.Check" TargetType="CheckBox">
    <Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
      <Border Background="Transparent"><DockPanel>
        <Border x:Name="Box" DockPanel.Dock="Left" Width="16" Height="16" CornerRadius="2" Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Control}" BorderThickness="1" VerticalAlignment="Center">
          <TextBlock x:Name="Mark" Text="&#xE73E;" FontFamily="{DynamicResource Font.Icon}" FontSize="12" Foreground="{DynamicResource B.OnAccent}" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/>
        </Border>
        <ContentPresenter Margin="12,0,0,0" HorizontalAlignment="Stretch" VerticalAlignment="Center"/>
      </DockPanel></Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <DataTemplate x:Key="Sync.Group">
    <CheckBox Style="{DynamicResource Sync.Check}" Tag="group" IsChecked="{Binding State.Tag, Mode=TwoWay}" AutomationProperties.Name="{Binding Name}">
      <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="172"/><ColumnDefinition Width="160"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
        <TextBlock Style="{DynamicResource Share.Line}" Margin="0,0,12,0" Text="{Binding Title}" ToolTip="{Binding Title}"/>
        <TextBlock Grid.Column="1" Style="{DynamicResource Sync.Sub}" Margin="0,0,12,0" Text="{Binding Right}"/>
        <TextBlock Grid.Column="2" Style="{DynamicResource Sync.Sub}" Margin="0,0,12,0" Text="{Binding Group}"/>
        <TextBlock Grid.Column="3" Style="{DynamicResource Sync.Sub}" Text="{Binding Count}"/>
      </Grid>
    </CheckBox>
  </DataTemplate>
  <DataTemplate x:Key="Sync.Line">
    <Border x:Name="Line">
      <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="28"/><ColumnDefinition Width="172"/><ColumnDefinition Width="160"/><ColumnDefinition/></Grid.ColumnDefinitions>
        <TextBlock x:Name="Op" Style="{DynamicResource Diff.Op}" Width="16" HorizontalAlignment="Left" VerticalAlignment="Center" Text="{Binding Op}"/>
        <TextBlock x:Name="Main" Grid.Column="1" Style="{DynamicResource Share.Line}" Margin="0,0,12,0" Text="{Binding Name}"/>
        <TextBlock Grid.Column="2" Style="{DynamicResource Sync.Sub}" Margin="0,0,12,0" Text="{Binding Account}"/>
        <TextBlock Grid.Column="3" Style="{DynamicResource Sync.Sub}" ToolTip="{Binding Dept}"><Run Text="{Binding Was, Mode=OneWay}"/><Run x:Name="After" Text="{Binding Dept, Mode=OneWay}"/></TextBlock>
      </Grid>
    </Border>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Op}" Value="+"><Setter TargetName="Line" Property="Background" Value="{DynamicResource B.Status.Success.Bg}"/><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/><Setter TargetName="Main" Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding Op}" Value="-"><Setter TargetName="Op" Property="Text" Value="−"/><Setter TargetName="Line" Property="Background" Value="{DynamicResource B.Status.Error.Bg}"/><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter TargetName="Main" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding Op}" Value="~"><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/><Setter TargetName="After" Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></DataTrigger>
      <!-- 체크를 끄면 색이 빠진다: 반영하지 않는다는 뜻 -->
      <DataTrigger Binding="{Binding State.Tag}" Value="False"><Setter TargetName="Line" Property="Background" Value="Transparent"/><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter TargetName="Main" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter TargetName="After" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <DataTemplate x:Key="Sync.Note"><TextBlock x:Name="Note" Style="{DynamicResource Sync.Sub}" Text="{Binding Title}" ToolTip="{Binding Tip}"/>
    <DataTemplate.Triggers><DataTrigger Binding="{Binding Kind}" Value="warn"><Setter TargetName="Note" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter TargetName="Note" Property="Margin" Value="28,0,0,0"/></DataTrigger></DataTemplate.Triggers>
  </DataTemplate>
  <DataTemplate x:Key="Sync.NewHead">
    <Border Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Muted}" BorderThickness="0,1,0,0">
      <DockPanel>
        <Button DockPanel.Dock="Right" Style="{DynamicResource Checklist.ActionLink}" Tag="all" Content="{Binding State.Tag}" Margin="8,0,-5,0"/>
        <TextBlock DockPanel.Dock="Left" Style="{DynamicResource T.Strong}" VerticalAlignment="Center" TextWrapping="NoWrap" Text="{Binding Title}"/>
        <TextBlock Style="{DynamicResource Sync.Sub}" Margin="8,0,0,0" Text="{Binding Count}"/>
      </DockPanel>
    </Border>
  </DataTemplate>
  <!-- 대장에 없는 공유폴더: 경로가 틀리면 칸 아래에 이유가 붙는다 -->
  <Style x:Key="Sync.Path" TargetType="TextBox" BasedOn="{StaticResource Form.Input}"><Setter Property="MinHeight" Value="28"/><Setter Property="Height" Value="28"/><Setter Property="MaxLength" Value="400"/>
    <Style.Triggers><DataTrigger Binding="{Binding State.IsEnabled}" Value="False"><Setter Property="BorderBrush" Value="{DynamicResource B.Status.Error.Icon}"/></DataTrigger></Style.Triggers>
  </Style>
  <DataTemplate x:Key="Sync.New">
    <Border BorderBrush="{DynamicResource B.Border.Muted}" BorderThickness="0,0,0,1">
      <Grid><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="312"/></Grid.ColumnDefinitions>
        <CheckBox Style="{DynamicResource Sync.Check}" Tag="new" Height="35" VerticalAlignment="Top" Margin="0,0,12,0" IsChecked="{Binding State.Tag, Mode=TwoWay}" AutomationProperties.Name="{Binding Name}">
          <DockPanel><TextBlock DockPanel.Dock="Left" Style="{DynamicResource Share.Line}" Width="160" Margin="0,0,12,0" Text="{Binding Title}" ToolTip="{Binding Title}"/><TextBlock Style="{DynamicResource Sync.Sub}" Text="{Binding Count}" ToolTip="{Binding Count}"/></DockPanel>
        </CheckBox>
        <StackPanel Grid.Column="1" Margin="0,3,0,0">
          <Grid><TextBox x:Name="Path" Style="{DynamicResource Sync.Path}" Text="{Binding Path, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" AutomationProperties.Name="{Binding PathName}"/>
            <TextBlock x:Name="Hint" Style="{DynamicResource Input.Hint}" Text="공유 경로 (나중에 적어도 됨)" Visibility="Collapsed"/></Grid>
          <TextBlock x:Name="Why" Style="{DynamicResource T.Error}" Margin="0,2,0,0" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding State.ToolTip}" Visibility="Collapsed"/>
        </StackPanel>
      </Grid>
    </Border>
    <DataTemplate.Triggers><DataTrigger Binding="{Binding Text, ElementName=Path}" Value=""><Setter TargetName="Hint" Property="Visibility" Value="Visible"/></DataTrigger>
      <DataTrigger Binding="{Binding State.IsEnabled}" Value="False"><Setter TargetName="Why" Property="Visibility" Value="Visible"/></DataTrigger></DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Sync.Row" TargetType="ListBoxItem">
    <Setter Property="Focusable" Value="False"/><Setter Property="Height" Value="{DynamicResource F.Height.FilterChip}"/><Setter Property="ContentTemplate" Value="{StaticResource Sync.Line}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Stretch"/></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <DataTrigger Binding="{Binding Kind}" Value="group"><Setter Property="ContentTemplate" Value="{StaticResource Sync.Group}"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/></DataTrigger>
      <DataTrigger Binding="{Binding Kind}" Value="note"><Setter Property="ContentTemplate" Value="{StaticResource Sync.Note}"/></DataTrigger>
      <DataTrigger Binding="{Binding Kind}" Value="warn"><Setter Property="ContentTemplate" Value="{StaticResource Sync.Note}"/></DataTrigger>
      <DataTrigger Binding="{Binding Kind}" Value="head"><Setter Property="ContentTemplate" Value="{StaticResource Sync.NewHead}"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/></DataTrigger>
      <DataTrigger Binding="{Binding Kind}" Value="new"><Setter Property="ContentTemplate" Value="{StaticResource Sync.New}"/><Setter Property="Height" Value="{DynamicResource F.Height.Tab}"/></DataTrigger>
      <MultiDataTrigger><MultiDataTrigger.Conditions><Condition Binding="{Binding Kind}" Value="new"/><Condition Binding="{Binding State.IsEnabled}" Value="False"/></MultiDataTrigger.Conditions><Setter Property="Height" Value="56"/></MultiDataTrigger>
      <DataTrigger Binding="{Binding Kind}" Value="gap"><Setter Property="Height" Value="4"/><Setter Property="ContentTemplate" Value="{x:Null}"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Sync.List" TargetType="ListBox" BasedOn="{StaticResource List.Steady}"><Setter Property="Focusable" Value="False"/><Setter Property="Margin" Value="0,0,-12,0"/><Setter Property="ItemContainerStyle" Value="{StaticResource Sync.Row}"/></Style>
</ResourceDictionary>
'@
    Find = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">
  <!-- 찾기 · 바꾸기 막대(메모 편집기 · 작업계획서) -->
  <Style x:Key="Find.Options" TargetType="StackPanel"><Setter Property="Margin" Value="4,0,0,0"/></Style>
  <Style x:Key="Find.Option" TargetType="ToggleButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Width" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="Padding" Value="0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}">
        <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/></Trigger>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Find.Bar" TargetType="Border">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
    <Setter Property="Padding" Value="0,0,0,8"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
  </Style>
</ResourceDictionary>
'@
    Editor = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">

  <!-- 편집 칸: 카드 안을 채우는 테두리 없는 여러 줄 입력 (메모 본문 등) -->
  <!-- 문서처럼 이어 쓰는 면이라 포커스 테두리 · 강조선을 그리지 않는다(커서가 표시). 11-17 사용자: 줄 둘레 파란 네모가 어색 -->
  <Style x:Key="Editor" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="IsInactiveSelectionHighlightEnabled" Value="True"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Body}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.Body.LineHeight}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Padding" Value="0"/>
    <Setter Property="TextWrapping" Value="Wrap"/>
    <Setter Property="AcceptsReturn" Value="True"/>
    <Setter Property="AcceptsTab" Value="True"/>
    <Setter Property="VerticalContentAlignment" Value="Top"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
      <Style.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderThickness" Value="0"/></Trigger></Style.Triggers>
  </Style>
  <!-- 제목 입력: 글자처럼 보이는 한 줄 입력 (포커스가 가면 아래 선이 강조색) -->
  <Style x:Key="Input.Title" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
    <Setter Property="BorderBrush" Value="Transparent"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Padding" Value="0,2"/>
    <Setter Property="MinHeight" Value="0"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H1}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H1.Weight}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.H1.LineHeight}"/>
    <!-- 포커스가 가면 아래 선이 1 굵어지는 만큼 안쪽 여백을 줄여, 아래 본문이 움직이지 않게 한다 -->
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/></Trigger><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="0,0,0,2"/><Setter Property="Padding" Value="0,2,0,1"/></Trigger></Style.Triggers>
  </Style>

  <DataTemplate x:Key="Memo.Item">
    <Grid>
      <Grid x:Name="FolderRow" Visibility="Collapsed" Margin="{Binding Indent}">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="16"/>
          <ColumnDefinition Width="20"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <TextBlock x:Name="FolderChevron" Grid.Column="0" Text="{Binding ChevronGlyph}" FontFamily="{DynamicResource Font.Icon}" FontSize="10" Foreground="{DynamicResource B.Text.Tertiary}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
        <TextBlock x:Name="FolderIcon" Grid.Column="1" Text="{Binding FolderGlyph}" Style="{DynamicResource T.Icon}" FontSize="{DynamicResource F.Body}" Foreground="{DynamicResource B.Text.Secondary}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
        <TextBlock x:Name="FolderName" Grid.Column="2" Text="{Binding Title}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center" Margin="4,0,0,0"/>
        <TextBlock x:Name="FolderCount" Grid.Column="3" Text="{Binding CountText}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" VerticalAlignment="Center" Margin="8,0,0,0"/>
      </Grid>
      <Grid x:Name="MemoRow" Margin="{Binding Indent}">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="Auto"/>
          <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        <TextBlock x:Name="DocIcon" Grid.Column="0" Text="&#xE8A5;" Visibility="{Binding DocIconShown}" Style="{DynamicResource T.Icon}" FontSize="{DynamicResource F.Caption}" Foreground="{DynamicResource B.Text.Tertiary}" VerticalAlignment="Center" Margin="0,0,6,0"/>
        <DockPanel Grid.Column="1">
          <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" Margin="12,0,0,0" VerticalAlignment="Center">
            <TextBlock Text="&#xE718;" Visibility="{Binding PinShown}" Style="{DynamicResource T.Icon}" FontSize="{DynamicResource F.Caption}" Foreground="{DynamicResource B.Text.Tertiary}" Margin="0,0,4,0"/>
            <TextBlock Text="{Binding Stamp}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap"/>
          </StackPanel>
          <TextBlock x:Name="Title" Text="{Binding Title}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
        </DockPanel>
      </Grid>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding RowKind}" Value="folder">
        <Setter TargetName="FolderRow" Property="Visibility" Value="Visible"/>
        <Setter TargetName="MemoRow" Property="Visibility" Value="Collapsed"/>
      </DataTrigger>
      <DataTrigger Binding="{Binding IsExpanded}" Value="True">
        <Setter TargetName="FolderName" Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
      </DataTrigger>
      <DataTrigger Binding="{Binding IsActiveFolder}" Value="True">
        <Setter TargetName="FolderChevron" Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
        <Setter TargetName="FolderIcon" Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
        <Setter TargetName="FolderName" Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
        <Setter TargetName="FolderName" Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
        <Setter TargetName="FolderCount" Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
      </DataTrigger>
      <DataTrigger Binding="{Binding IsUnfiled}" Value="True">
        <Setter TargetName="FolderIcon" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
        <Setter TargetName="FolderName" Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
      </DataTrigger>
      <DataTrigger Binding="{Binding Title}" Value="">
        <Setter TargetName="Title" Property="Text" Value="제목 없음"/>
        <Setter TargetName="Title" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
      </DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Memo.List" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.Item}"/>
    <Setter Property="ItemContainerStyle" Value="{DynamicResource Memo.Row}"/>
  </Style>

  <!-- 메모 칸(pane): 맨 위 탭 줄이 카드 가장자리에 붙도록 안쪽 여백 없는 카드 -->
  <Style x:Key="Memo.Pane" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"/>
  <Style x:Key="Memo.TabBar" TargetType="Border">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.MemoTabBar}"/>
    <Setter Property="Padding" Value="9,6,8,6"/>
  </Style>
  <Style x:Key="Memo.Tab" TargetType="Button">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderBrush" Value="Transparent"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.MemoTab}"/>
    <Setter Property="MinWidth" Value="{DynamicResource F.MemoTab.MinWidth}"/>
    <Setter Property="MaxWidth" Value="{DynamicResource F.MemoTab.MaxWidth}"/>
    <Setter Property="Padding" Value="12,0,0,0"/>
    <Setter Property="Margin" Value="0,0,4,0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid>
        <Border Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="False"/></Border>
        <Border Height="2" Margin="8,0" Background="{TemplateBinding BorderBrush}" VerticalAlignment="Bottom"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Memo.Tab.Selected" TargetType="Button" BasedOn="{StaticResource Memo.Tab}">
    <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
  </Style>
  <Style x:Key="Memo.Tab.Current" TargetType="Button" BasedOn="{StaticResource Memo.Tab.Selected}"/>
  <Style x:Key="Memo.TabText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="TextWrapping" Value="NoWrap"/>
    <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <!-- 탭의 닫기(X). 탭 바탕(마우스 올림 · 선택)과 겹치지 않게 마우스 올림은 테두리 색 -->
  <Style x:Key="Memo.TabClose" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="24"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.MemoTab}"/>
    <Setter Property="Margin" Value="0"/>
    <Setter Property="FontSize" Value="10"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="4">
        <TextBlock Text="&#xE711;" FontFamily="{DynamicResource Font.Icon}" FontSize="10" HorizontalAlignment="Center" VerticalAlignment="Center" Foreground="{TemplateBinding Foreground}"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 탭이 최소 폭으로도 넘칠 때 탭 줄 양 끝의 스크롤 단추(‹ ›). 닫기 영역과 같은 24 × 28 · 글리프 10.
       내용은 아이콘 글자 하나. Windows 탭(TabView)처럼 포커스를 받지 않는다.
       ‹(Memo.TabScroll)는 탭과 사이 4, ›(Memo.TabScroll.End)는 탭 · 보기 단추와 사이 4 -->
  <Style x:Key="Memo.TabScroll" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="24"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.MemoTab}"/>
    <Setter Property="Margin" Value="0,0,4,0"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/>
    <Setter Property="FontSize" Value="10"/>
    <Setter Property="Focusable" Value="False"/>
  </Style>
  <Style x:Key="Memo.TabScroll.End" TargetType="Button" BasedOn="{StaticResource Memo.TabScroll}">
    <Setter Property="Margin" Value="4,0,4,0"/>
  </Style>
  <!-- 탭들을 놓는 줄. 탭마다 오른쪽 간격 4가 붙으므로 마지막 탭의 간격은 줄 폭에서 뺀다(끝까지 스크롤하면 마지막 탭이 › 단추와 4 사이).
       왼쪽 맞춤이라 줄 폭이 탭 폭 합을 따른다(글자 크기 설정 등으로 탭 폭이 바뀌면 크기 변화로 알 수 있음) -->
  <Style x:Key="Memo.TabStrip" TargetType="StackPanel">
    <Setter Property="Orientation" Value="Horizontal"/>
    <Setter Property="HorizontalAlignment" Value="Left"/>
    <Setter Property="Margin" Value="0,0,-4,0"/>
  </Style>
  <Style x:Key="Memo.ListBody" TargetType="DockPanel"><Setter Property="Margin" Value="12,0,12,8"/></Style>
  <Style x:Key="Memo.SearchRow" TargetType="DockPanel"><Setter Property="Margin" Value="0,0,0,8"/></Style>
  <Style x:Key="Memo.Chips" TargetType="WrapPanel"><Setter Property="Margin" Value="0,0,0,4"/></Style>
  <Style x:Key="Memo.ViewRow" TargetType="DockPanel"><Setter Property="Margin" Value="0,0,0,4"/></Style>
  <!-- 목록 폭 안에 네 칸을 같은 폭으로 두는 작은 나눔 버튼(높이 28 · F.Caption) -->
  <Style x:Key="Memo.ModeStrip" TargetType="Border" BasedOn="{StaticResource Seg.Box}"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/></Style>
  <Style x:Key="Memo.ModeTab" TargetType="RadioButton" BasedOn="{StaticResource Seg}">
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="MinHeight" Value="24"/><Setter Property="Padding" Value="4,0"/>
  </Style>
  <Style x:Key="Memo.ViewPick" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="BorderThickness" Value="0"/><Setter Property="Background" Value="Transparent"/><Setter Property="Padding" Value="4,0"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/><Setter Property="HorizontalAlignment" Value="Left"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
  </Style>
  <Style x:Key="Memo.FolderCrumb" TargetType="Button">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/>
    <Setter Property="MinHeight" Value="24"/>
    <Setter Property="Padding" Value="8,0"/>
    <Setter Property="Margin" Value="0,0,0,4"/>
    <Setter Property="HorizontalAlignment" Value="Left"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Memo.FolderCrumb.Unfiled" TargetType="Button" BasedOn="{StaticResource Memo.FolderCrumb}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Subtle}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Subtle}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Memo.Tag" TargetType="Button">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Small}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Chip}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="0,0,4,0"/>
    <Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="False"/></Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/></Trigger>
    </Style.Triggers>
  </Style>
  <DataTemplate x:Key="Memo.TocItem">
    <TextBlock Text="{Binding Text}" Margin="{Binding Indent}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center" ToolTip="{Binding Text}"/>
  </DataTemplate>
  <Style x:Key="Memo.TocRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Checklist}"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Padding" Value="8,0"/>
  </Style>
  <Style x:Key="Memo.Toc" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.TocItem}"/>
    <Setter Property="ItemContainerStyle" Value="{DynamicResource Memo.TocRow}"/>
    <Setter Property="Margin" Value="8,0,8,8"/>
  </Style>
  <!-- 두 칸 사이 경계: 폭 8(칸 사이 간격)을 끌어 폭을 바꾼다. 마우스를 올리거나 끌 때만 가운데 선이 보인다 -->
  <Style x:Key="Memo.Splitter" TargetType="GridSplitter">
    <Setter Property="Width" Value="8"/>
    <Setter Property="HorizontalAlignment" Value="Stretch"/>
    <Setter Property="VerticalAlignment" Value="Stretch"/>
    <Setter Property="ResizeDirection" Value="Columns"/>
    <Setter Property="ResizeBehavior" Value="PreviousAndNext"/>
    <Setter Property="Cursor" Value="SizeWE"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="GridSplitter">
          <Grid Background="Transparent">
            <Border x:Name="Line" Width="2" CornerRadius="1" Margin="0,16" Background="Transparent"/>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True">
              <Setter TargetName="Line" Property="Background" Value="{DynamicResource B.InputBorder}"/>
            </Trigger>
            <Trigger Property="IsKeyboardFocused" Value="True">
              <Setter TargetName="Line" Property="Background" Value="{DynamicResource B.Text}"/>
            </Trigger>
            <Trigger Property="IsDragging" Value="True">
              <Setter TargetName="Line" Property="Background" Value="{DynamicResource B.Accent}"/>
            </Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <!-- 빠른 이동(Ctrl+O): 메모 화면 위 가운데에 겹쳐 뜨는 검색 상자 + 결과 목록. 외곽 면은 Overlay.Shadow를 뒤에 깐다 -->
  <Style x:Key="Memo.QuickHost" TargetType="Grid">
    <Setter Property="Width" Value="560"/>
    <Setter Property="HorizontalAlignment" Value="Center"/>
    <Setter Property="VerticalAlignment" Value="Top"/>
    <Setter Property="Margin" Value="0,24,0,0"/>
  </Style>
  <!-- 떠 있는 면: B.Bg.Raised · 선 1 B.Border.Default · 모서리 8 (값 문서 8절 메모 「빠른 이동」). 뒤 화면과 경계가 보이게 -->
  <Style x:Key="Memo.QuickPanel" TargetType="Border" BasedOn="{StaticResource Card}">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Overlay}"/>
    <Setter Property="Padding" Value="12"/>
  </Style>
  <DataTemplate x:Key="Memo.QuickItem">
    <StackPanel>
      <TextBlock Text="{Binding Title}" Style="{DynamicResource T.Strong}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
      <TextBlock x:Name="Sub" Text="{Binding Sub}" Style="{DynamicResource T.Sub}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
    </StackPanel>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Sub}" Value=""><Setter TargetName="Sub" Property="Visibility" Value="Collapsed"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Memo.QuickList" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.QuickItem}"/>
    <Setter Property="MaxHeight" Value="400"/>
    <Setter Property="Margin" Value="0,8,0,0"/>
  </Style>

  <!-- 마크다운 보기 (Markdown.psm1). 문서 요소(Paragraph · Section · Run …)의 모양 -->
  <!-- RichTextBox는 배치할 때 문서 좌우에 5씩 여백을 넣는다(PagePadding 5,0). 안쪽 여백 -5로 없애서 옆 글과 줄을 맞춘다 -->
  <Style x:Key="Md.View" TargetType="RichTextBox">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Padding" Value="-5,0,-5,0"/>
    <Setter Property="AcceptsTab" Value="False"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/>
  </Style>
  <!-- 빈 메모 본문의 예시 글자: 본문 글자와 같은 크기 · 줄 높이, 예시 글자 색(값 문서 8절 메모) -->
  <Style x:Key="Memo.BodyHint" TargetType="TextBlock">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Body}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.Body.LineHeight}"/>
    <Setter Property="LineStackingStrategy" Value="BlockLineHeight"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Setter Property="TextWrapping" Value="NoWrap"/>
    <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    <Setter Property="VerticalAlignment" Value="Top"/>
    <Setter Property="HorizontalAlignment" Value="Left"/>
    <Setter Property="IsHitTestVisible" Value="False"/>
  </Style>
  <!-- 원문 보기: 원문 칸(Editor)처럼 줄 높이 안에서 글자를 위에 붙인다 -->
  <Style x:Key="Memo.BodyHint.Source" TargetType="TextBlock" BasedOn="{StaticResource Memo.BodyHint}">
    <Setter Property="LineStackingStrategy" Value="MaxHeight"/>
  </Style>
  <!-- 메모 편집 · 읽기 보기: 문서처럼 읽고 이어 쓰는 면이라 바깥 포커스 네모를 그리지 않는다(원문 칸 · 섬과 같음, 값 문서 7절 입력칸) -->
  <Style x:Key="Memo.View" TargetType="RichTextBox" BasedOn="{StaticResource Md.View}">
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
  </Style>
  <Style x:Key="Md.Doc" TargetType="FlowDocument">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.Body.LineHeight}"/>
    <Setter Property="PagePadding" Value="0"/>
    <Setter Property="TextAlignment" Value="Left"/>
  </Style>
  <Style x:Key="Md.P" TargetType="Paragraph"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Md.PTight" TargetType="Paragraph"><Setter Property="Margin" Value="0"/></Style>
  <Style x:Key="Md.List" TargetType="List">
    <Setter Property="Margin" Value="0,0,0,12"/>
    <Setter Property="Padding" Value="24,0,0,0"/>
  </Style>
  <Style x:Key="Md.ListNested" TargetType="List" BasedOn="{StaticResource Md.List}"><Setter Property="Margin" Value="0,4,0,0"/></Style>
  <Style x:Key="Md.ListItem" TargetType="ListItem"><Setter Property="Margin" Value="0,0,0,4"/></Style>
  <Style x:Key="Md.Quote" TargetType="Section">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Md.QuoteBar}"/>
    <Setter Property="BorderThickness" Value="3,0,0,0"/>
    <Setter Property="Padding" Value="16,4,0,4"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
    <Setter Property="Foreground" Value="{DynamicResource B.SubText}"/>
  </Style>
  <Style x:Key="Md.Callout" TargetType="Section">
    <Setter Property="BorderThickness" Value="3,0,0,0"/>
    <Setter Property="Padding" Value="16,12,16,12"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
  </Style>
  <Style x:Key="Md.CalloutTitle" TargetType="Paragraph">
    <Setter Property="FontWeight" Value="SemiBold"/>
    <Setter Property="Margin" Value="0,0,0,8"/>
  </Style>
  <Style x:Key="Md.FoldLink" TargetType="Hyperlink">
    <Setter Property="TextDecorations" Value="{x:Null}"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="TextDecorations" Value="Underline"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Md.CodeBlock" TargetType="Section">
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Padding" Value="12,0,8,12"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
  </Style>
  <Style x:Key="Md.CodeHead" TargetType="BlockUIContainer"><Setter Property="Margin" Value="0"/></Style>
  <Style x:Key="Md.CodeText" TargetType="Paragraph">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Code}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.Code.LineHeight}"/>
    <Setter Property="Margin" Value="0"/>
  </Style>
  <Style x:Key="Md.CodeNote" TargetType="Paragraph">
    <Setter Property="FontSize" Value="{DynamicResource F.Small}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Warn}"/>
    <Setter Property="Margin" Value="0,0,0,8"/>
  </Style>
  <Style x:Key="Md.InlineCode" TargetType="Run">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Code}"/>
    <!-- 굵기 · 글자색은 문단에서 물려받는다(본문 400 · B.Text.Primary). 조각마다 동적 리소스를 더 찾으면 긴 메모 그리기가 느려진다(11-17 측정) -->
    <Setter Property="Background" Value="{DynamicResource B.Code.InlineBg}"/>
  </Style>
  <Style x:Key="Md.Math" TargetType="Paragraph">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
    <Setter Property="Padding" Value="12,8"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
    <Setter Property="TextAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Md.Mark" TargetType="Span"><Setter Property="Background" Value="{DynamicResource B.Md.Mark}"/></Style>
  <Style x:Key="Md.Sup" TargetType="Span">
    <Setter Property="BaselineAlignment" Value="Superscript"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Small}"/>
  </Style>
  <Style x:Key="Md.Sub" TargetType="Span">
    <Setter Property="BaselineAlignment" Value="Subscript"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Small}"/>
  </Style>
  <Style x:Key="Md.Tag" TargetType="Span">
    <Setter Property="Background" Value="{DynamicResource B.Chip}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.ChipText}"/>
  </Style>
  <Style x:Key="Md.Link" TargetType="Hyperlink">
    <Setter Property="Foreground" Value="{DynamicResource B.AccentStrong}"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.AccentHover}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Md.TagLink" TargetType="Hyperlink" BasedOn="{StaticResource Md.Link}">
    <Setter Property="Background" Value="{DynamicResource B.AccentSoft}"/>
    <Setter Property="TextDecorations" Value="{x:Null}"/>
  </Style>
  <Style x:Key="Md.FnRef" TargetType="Hyperlink" BasedOn="{StaticResource Md.Link}">
    <Setter Property="BaselineAlignment" Value="Superscript"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Small}"/>
    <Setter Property="TextDecorations" Value="{x:Null}"/>
  </Style>
  <Style x:Key="Md.TaskLink" TargetType="Hyperlink">
    <Setter Property="TextDecorations" Value="{x:Null}"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Hover}"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 문서 안 체크 상자: 7절 체크리스트 상자를 아이콘 글자 하나로 그린다(컨트롤을 줄마다 만들지 않아 긴 목록도 가볍고, 감싼 링크가 누름을 받는다).
       미완료 = 빈 상자 E739 B.Border.Control, 완료 = 채운 상자 + 비운 체크 E73D B.Accent(체크는 바탕색으로 보임) -->
  <Style x:Key="Md.TaskBox" TargetType="Run">
    <Setter Property="FontSize" Value="16"/><Setter Property="BaselineAlignment" Value="Center"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Border.Control}"/>
  </Style>
  <Style x:Key="Md.TaskBox.Done" TargetType="Run" BasedOn="{StaticResource Md.TaskBox}">
    <Setter Property="Foreground" Value="{DynamicResource B.Accent}"/>
  </Style>
  <Style x:Key="Md.TaskDone" TargetType="Span"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Style>
  <Style x:Key="Md.Hr" TargetType="BlockUIContainer"><Setter Property="Margin" Value="0,8,0,20"/></Style>
  <Style x:Key="Md.Figure" TargetType="BlockUIContainer"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Md.FigureTight" TargetType="BlockUIContainer" BasedOn="{StaticResource Md.CodeHead}"/>
  <Style x:Key="Md.FigureBox" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Card}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="CornerRadius" Value="8"/>
    <Setter Property="Padding" Value="12,0,8,16"/>
  </Style>
  <Style x:Key="Md.Table" TargetType="Table">
    <Setter Property="CellSpacing" Value="0"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Margin" Value="0"/>
  </Style>
  <!-- 본문 표는 가로 스크롤 칸 안의 문서에 둔다(값 문서 8절 메모 「표」): 블록(아래 12) > 스크롤 > 읽기 전용 상자 > 문서 > 표.
       칸이 넉넉하면 가로 스크롤을 끄고 표가 글 폭을 채운다. 넓으면 Set-WtDocumentTableWidths가 상자 폭을 정하고 가로 스크롤을 켠다 -->
  <Style x:Key="Md.TableBox" TargetType="BlockUIContainer" BasedOn="{StaticResource Md.Figure}"/>
  <Style x:Key="Md.TableScroll" TargetType="ScrollViewer" BasedOn="{StaticResource {x:Type ScrollViewer}}">
    <Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Disabled"/>
    <Setter Property="Focusable" Value="False"/>
  </Style>
  <Style x:Key="Md.TableView" TargetType="RichTextBox" BasedOn="{StaticResource Md.View}">
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="IsTabStop" Value="False"/>
    <Setter Property="IsReadOnly" Value="True"/>
    <Setter Property="IsDocumentEnabled" Value="True"/>
    <Setter Property="IsUndoEnabled" Value="False"/>
    <Setter Property="IsInactiveSelectionHighlightEnabled" Value="True"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Disabled"/>
    <!-- 안쪽 스크롤 없이 문서만 그린다(가로 스크롤은 바깥 칸이 맡음, 표가 많은 메모도 가볍게). 안쪽 여백 -5가 문서의 PagePadding 5를 상쇄한다.
         Mark: 본문에서 이어진 끌기가 이 표 안에서 시작 · 끝날 때 고른 칸 글자 자리를 선택 색으로 덮는다(WPF 선택은 칸을 넘으면 칸 · 행 단위로 넓어져서 따로 칠함) -->
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="RichTextBox">
          <Grid>
            <Decorator x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}"/>
            <Path x:Name="Mark" IsHitTestVisible="False" Fill="{TemplateBinding SelectionBrush}" Opacity="{TemplateBinding SelectionOpacity}"/>
          </Grid>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
    <!-- 선택 색은 바깥 보기를 따른다: 바깥에서 표를 지나게 고르면 포커스 없는 표 칸도 다른 글과 같은 색으로 칠한다
         (WPF 기본은 포커스 없는 상자를 옅은 회색으로 칠함). 바깥이 고르기를 쉬면서 비활성 선택을 숨기면 표 칸도 숨기고, 표 칸 자신이 포커스를 가지면 강조 색 -->
    <Setter Property="SelectionBrush" Value="{Binding SelectionBrush, RelativeSource={RelativeSource AncestorType=RichTextBox}}"/>
    <Style.Triggers>
      <MultiDataTrigger>
        <MultiDataTrigger.Conditions>
          <Condition Binding="{Binding IsSelectionActive, RelativeSource={RelativeSource AncestorType=RichTextBox}}" Value="False"/>
          <Condition Binding="{Binding IsInactiveSelectionHighlightEnabled, RelativeSource={RelativeSource AncestorType=RichTextBox}}" Value="False"/>
        </MultiDataTrigger.Conditions>
        <Setter Property="SelectionBrush" Value="Transparent"/>
      </MultiDataTrigger>
      <Trigger Property="IsSelectionActive" Value="True">
        <Setter Property="SelectionBrush" Value="{DynamicResource {x:Static SystemColors.HighlightBrushKey}}"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Md.Td" TargetType="TableCell">
    <Setter Property="Padding" Value="12,6"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
  </Style>
  <Style x:Key="Md.Th" TargetType="TableCell" BasedOn="{StaticResource Md.Td}">
    <Setter Property="FontWeight" Value="SemiBold"/>
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
  </Style>
  <Style x:Key="Md.Props" TargetType="Table" BasedOn="{StaticResource Md.Table}">
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
    <Setter Property="Margin" Value="0,0,0,16"/>
  </Style>
  <Style x:Key="Md.PropKey" TargetType="TableCell">
    <Setter Property="Padding" Value="12,4"/>
    <Setter Property="Foreground" Value="{DynamicResource B.SubText}"/>
  </Style>
  <Style x:Key="Md.PropValue" TargetType="TableCell"><Setter Property="Padding" Value="12,4"/></Style>
  <Style x:Key="Md.Footnotes" TargetType="Section">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="0,1,0,0"/>
    <Setter Property="Padding" Value="0,12,0,0"/>
    <Setter Property="Margin" Value="0,12,0,0"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Small}"/>
    <Setter Property="LineHeight" Value="Auto"/>
    <Setter Property="Foreground" Value="{DynamicResource B.SubText}"/>
  </Style>
  <!-- 그리면 보이지 않는 줄(링크 정의 · 주석)을 편집 화면에서 원문 그대로 흐리게 -->
  <Style x:Key="Md.Raw" TargetType="Paragraph">
    <Setter Property="Foreground" Value="{DynamicResource B.SubText}"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
  </Style>
  <!-- 끝낸 할 일 항목을 그 자리에서 고칠 때: 그린 글(Md.TaskDone)과 같은 흐린 글자색 -->
  <Style x:Key="Memo.IslandDone" TargetType="TextBox" BasedOn="{StaticResource Memo.Island}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
  </Style>
  <Style x:Key="Memo.IslandCode" TargetType="TextBox" BasedOn="{StaticResource Memo.Island}">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Code}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.Code.LineHeight}"/>
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
    <Setter Property="Padding" Value="12,8"/>
  </Style>
  <!-- 섬을 담는 블록: 그린 문단과 같은 아래 여백 -->
  <Style x:Key="Memo.IslandBox" TargetType="BlockUIContainer"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Memo.SuggestRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="Padding" Value="8,6"/>
    <Setter Property="Margin" Value="0"/>
    <Setter Property="Focusable" Value="False"/>
  </Style>
  <DataTemplate x:Key="Memo.SuggestItem">
    <TextBlock Text="{Binding}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
  </DataTemplate>
  <Style x:Key="Memo.SuggestList" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemContainerStyle" Value="{StaticResource Memo.SuggestRow}"/>
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.SuggestItem}"/>
    <Setter Property="MaxHeight" Value="240"/>
  </Style>
  <Style x:Key="Memo.TitleText" TargetType="TextBlock" BasedOn="{StaticResource Task.Text}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H1}"/><Setter Property="FontWeight" Value="{DynamicResource F.Memo.H1.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.H1.LineHeight}"/><Setter Property="Padding" Value="2,2,2,3"/>
  </Style>
  <Style x:Key="Memo.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="ToolTip" Value=""/>
    <Setter Property="AutomationProperties.Name" Value="{Binding Title}"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding Title}" Value=""><Setter Property="AutomationProperties.Name" Value="제목 없음"/></DataTrigger>
      <DataTrigger Binding="{Binding IsTreeRow}" Value="True"><Setter Property="BorderThickness" Value="0"/></DataTrigger>
      <DataTrigger Binding="{Binding IsUnfiled}" Value="True">
        <Setter Property="BorderThickness" Value="0,1,0,0"/>
        <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
      </DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Memo.PickEmpty" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="IsHitTestVisible" Value="False"/></Style>
  <!-- 메모 모달 창(디자인 8절 메모): 카드 맨 위 머리 줄 48 + 아래 선 1(뒤로 · 제목 칸 · 보기/편집 · 메모 탭에서 열기), 그 아래 편집기 -->
  <Style x:Key="MemoModal.Head" TargetType="Border"><Setter Property="MinHeight" Value="48"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="MemoModal.Title" TargetType="TextBox" BasedOn="{StaticResource Input.Title}">
    <Setter Property="FontSize" Value="{DynamicResource F.Subtitle}"/><Setter Property="FontWeight" Value="{DynamicResource F.Subtitle.Weight}"/><Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Subtitle.LineHeight}"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="MemoModal.Back" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="MemoModal.Tools" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="Margin" Value="12,0,8,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="MemoModal.Open" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <!-- 알람 창(core\Notice.psm1, 디자인 7절 「알람 창」): 폭 360 · B.Bg.Raised · 선 1 B.Border.Default · 머리 32 · 누르는 본문 · 단추 줄.
       선 1 안쪽 기준이라 창 가장자리 값에서 1을 뺀다: 머리 왼쪽 16 → 15 · 오른쪽 8 → 7, 본문 좌우 8 → 7, 단추 오른쪽 · 아래 16 → 15 -->
  <Style x:Key="Capture.Body" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Margin" Value="8,0,8,8"/></Style>
  <Style x:Key="Capture.Status" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    <Setter Property="TextAlignment" Value="Right"/><Setter Property="MinWidth" Value="56"/><Setter Property="MaxWidth" Value="160"/><Setter Property="Margin" Value="8,0,4,0"/>
  </Style>
  <Style x:Key="Capture.Status.Error" TargetType="TextBlock" BasedOn="{StaticResource Capture.Status}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <Style x:Key="Capture.Add" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="4,0,0,0"/></Style>
  <Style x:Key="Capture.Tool" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="ToolTipService.ShowOnDisabled" Value="True"/></Style>
  <!-- 지운 뒤 10초 보이는 실행 취소 줄: 글 칸 아래, 글과 같은 왼쪽 16 -->
  <Style x:Key="Capture.Undo" TargetType="DockPanel"><Setter Property="Margin" Value="16,4,16,8"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <!-- 찾아 열기(Ctrl+O): 카드 위쪽에 겹쳐 뜨는 면. 창이 좁아도 좌우 24를 남기고, 넓어도 메모 빠른 이동과 같은 560까지 -->
  <Style x:Key="Capture.QuickHost" TargetType="Grid">
    <Setter Property="MaxWidth" Value="560"/>
    <Setter Property="VerticalAlignment" Value="Top"/>
    <Setter Property="Margin" Value="24,8,24,8"/>
  </Style>
  <DataTemplate x:Key="Capture.QuickItem">
    <DockPanel>
      <TextBlock DockPanel.Dock="Right" Text="{Binding Stamp}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" VerticalAlignment="Center" Margin="12,0,0,0"/>
      <TextBlock Text="{Binding Title}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
    </DockPanel>
  </DataTemplate>
  <Style x:Key="Capture.QuickList" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemTemplate" Value="{StaticResource Capture.QuickItem}"/>
    <Setter Property="Margin" Value="0,8,0,0"/>
  </Style>
  <!-- 본문 칸: 문서처럼 이어 쓰는 면이라 포커스 네모 · 테두리가 없다(메모 원문 칸 · 섬과 같음). 줄이 넘치면 칸 안에서 세로로 스크롤한다 -->
  <Style x:Key="Capture.Box" TargetType="TextBox">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Padding" Value="16,12,16,12"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="CaretBrush" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.Body.LineHeight}"/>
    <Setter Property="TextBlock.LineStackingStrategy" Value="BlockLineHeight"/>
    <Setter Property="TextWrapping" Value="Wrap"/>
    <Setter Property="AcceptsReturn" Value="True"/>
    <Setter Property="AcceptsTab" Value="False"/>
    <Setter Property="VerticalContentAlignment" Value="Top"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
    <Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/>
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
  </Style>

  <!-- 인쇄 미리보기 · 설정 모달 창(New-WtPrintModal). 종이 내용 색(Print.Paper · Ink …)은 인쇄물 고정값, 창 틀은 3판 토큰이다 -->
  <SolidColorBrush x:Key="Print.Paper" Color="#FFFFFF"/>
  <SolidColorBrush x:Key="Print.Border" Color="#DAE0E6"/>
  <Style x:Key="Print.PreviewCard" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Padding" Value="12,12,12,8"/></Style>
  <Style x:Key="Print.Canvas" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
  </Style>
  <Style x:Key="Print.PaperFrame" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource Print.Paper}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource Print.Border}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="HorizontalAlignment" Value="Center"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Print.ToolBar" TargetType="DockPanel"><Setter Property="Height" Value="32"/><Setter Property="Margin" Value="0,8,0,0"/></Style>
  <Style x:Key="Print.ToolBtn" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Width" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="MinHeight" Value="0"/><Setter Property="Padding" Value="0"/>
  </Style>
  <Style x:Key="Print.FitBtn" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/><Setter Property="MinHeight" Value="0"/>
    <Setter Property="Padding" Value="12,0"/><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="Margin" Value="4,0,0,0"/>
  </Style>
  <Style x:Key="Print.PageInfo" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="MinWidth" Value="64"/><Setter Property="TextAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="Margin" Value="4,0"/>
  </Style>
  <Style x:Key="Print.ZoomText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="MinWidth" Value="48"/><Setter Property="TextAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="Margin" Value="4,0"/>
  </Style>
  <Style x:Key="Print.SettingsCard" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Width" Value="280"/></Style>
  <Style x:Key="Print.SettingsBody" TargetType="StackPanel"><Setter Property="Margin" Value="14,12,14,12"/></Style>
  <Style x:Key="Print.Label" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="LineHeight" Value="{DynamicResource F.Body.LineHeight}"/>
    <Setter Property="Margin" Value="0,8,0,3"/><Setter Property="TextWrapping" Value="NoWrap"/>
  </Style>
  <Style x:Key="Print.Combo" TargetType="ComboBox" BasedOn="{StaticResource Combo}">
    <Setter Property="HorizontalAlignment" Value="Stretch"/>
    <Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
  </Style>
  <DataTemplate x:Key="Print.DestItem">
    <DockPanel>
      <TextBlock x:Name="DestIcon" DockPanel.Dock="Left" Text="{Binding IconText}" Style="{DynamicResource T.Icon}" FontSize="14" Foreground="{DynamicResource B.Text.Secondary}" Margin="0,0,8,0"/>
      <TextBlock x:Name="DestName" Text="{Binding Label}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
    </DockPanel>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding IsPdf}" Value="True"><Setter TargetName="DestIcon" Property="Foreground" Value="{DynamicResource B.Accent}"/></DataTrigger>
      <DataTrigger Binding="{Binding Available}" Value="False">
        <Setter TargetName="DestIcon" Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
        <Setter TargetName="DestName" Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
      </DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Print.SegBox" TargetType="Border" BasedOn="{StaticResource Seg.Box}"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/></Style>
  <Style x:Key="Print.Seg" TargetType="RadioButton" BasedOn="{StaticResource Seg}"><Setter Property="Padding" Value="8,0"/><Setter Property="HorizontalAlignment" Value="Stretch"/></Style>
  <Style x:Key="Print.Check" TargetType="CheckBox" BasedOn="{StaticResource Check}">
    <Setter Property="Margin" Value="0,1.5"/><Setter Property="MinHeight" Value="24"/>
  </Style>
  <Style x:Key="Print.Div" TargetType="Border" BasedOn="{StaticResource Divider}"><Setter Property="Margin" Value="0,8,0,8"/></Style>
  <Style x:Key="Print.Link" TargetType="Button" BasedOn="{StaticResource Btn.Link}">
    <Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Padding" Value="0,0"/><Setter Property="MinHeight" Value="24"/>
  </Style>
  <Style x:Key="Print.Bar" TargetType="DockPanel"><Setter Property="Height" Value="56"/><Setter Property="Margin" Value="16,0,8,0"/></Style>
</ResourceDictionary>
'@
}
$script:styles = $null

# 스타일 사전 (처음 부를 때 한 번 만든다)
# 창 짜임 XAML도 공통 UI에서만 모양을 정한다. 이벤트와 상태는 Shell이 맡는다.
function Get-WtShellXaml {
@'
<Window {NS}
    Title="WorkTool" Style="{DynamicResource Shell.Window}"
    WindowStartupLocation="CenterScreen" WindowStyle="None" AllowsTransparency="True" ResizeMode="CanResize"
    Background="Transparent" UseLayoutRounding="True" SnapsToDevicePixels="True"
    TextOptions.TextFormattingMode="Ideal"
    FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Body}" Foreground="{DynamicResource B.Text}">
  <WindowChrome.WindowChrome>
    <WindowChrome CaptionHeight="32" ResizeBorderThickness="6" GlassFrameThickness="0" CornerRadius="0" UseAeroCaptionButtons="False"/>
  </WindowChrome.WindowChrome>
  <Border Background="{DynamicResource B.Bg.Canvas}">
    <Grid>
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <DockPanel x:Name="TitleBar" Height="{DynamicResource F.Chrome.Height}" Background="{DynamicResource B.Bg.Canvas}">
        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
          <!-- 빠른 적기(등록한 켜진 탭이 있을 때만). 이름 · 툴팁은 등록한 것으로 셸이 쓴다 -->
          <Button x:Name="CaptureButton" Style="{DynamicResource Btn.TitleAction}" WindowChrome.IsHitTestVisibleInChrome="True" Visibility="Collapsed" AutomationProperties.AutomationId="CaptureButton">
            <TextBlock Text="&#xE70B;" Style="{DynamicResource T.TitleActionIcon}"/>
          </Button>
          <Button x:Name="HelpButton" Style="{DynamicResource Btn.TitleAction}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="도움말 (F1)" AutomationProperties.AutomationId="HelpButton" AutomationProperties.Name="도움말">
            <TextBlock Text="&#xE897;" Style="{DynamicResource T.TitleActionIcon}"/>
          </Button>
          <Button x:Name="SettingsButton" Style="{DynamicResource Btn.TitleAction}" Margin="0,0,8,0" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="설정 (Ctrl+,)" AutomationProperties.AutomationId="SettingsButton" AutomationProperties.Name="설정">
            <TextBlock Text="&#xE713;" Style="{DynamicResource T.TitleActionIcon}"/>
          </Button>
          <Button x:Name="MinButton" Style="{DynamicResource Btn.Chrome}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="최소화" AutomationProperties.Name="최소화">
            <TextBlock Text="&#xE921;" Style="{DynamicResource T.Icon}" FontSize="10"/>
          </Button>
          <Button x:Name="MaxButton" Style="{DynamicResource Btn.Chrome}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="최대화" AutomationProperties.Name="최대화">
            <TextBlock x:Name="MaxGlyph" Text="&#xE922;" Style="{DynamicResource T.Icon}" FontSize="10"/>
          </Button>
          <Button x:Name="CloseButton" Style="{DynamicResource Btn.Close}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="닫기" AutomationProperties.Name="닫기">
            <TextBlock Text="&#xE8BB;" Style="{DynamicResource T.Icon}" FontSize="10"/>
          </Button>
        </StackPanel>
        <StackPanel Orientation="Horizontal">
          <Border x:Name="BrandLogo" Style="{DynamicResource Shell.Brand}"><TextBlock Text="W" Style="{DynamicResource Shell.BrandLetter}"/></Border>
          <TextBlock Text="WorkTool" Style="{DynamicResource T.Sub}" Margin="8,0,0,0" VerticalAlignment="Center"/>
        </StackPanel>
      </DockPanel>
      <Grid Grid.Row="1">
        <Grid.ColumnDefinitions><ColumnDefinition x:Name="NavColumn" Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
        <Border x:Name="NavBorder" Width="{DynamicResource F.Nav.Width}" Background="{DynamicResource B.Bg.Canvas}">
            <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False">
              <StackPanel x:Name="NavPanel" Margin="8,8,8,0"/>
            </ScrollViewer>
        </Border>
        <Grid Grid.Column="1" Margin="0,0,8,8">
          <ContentControl x:Name="WarmHost" Focusable="False" Visibility="Hidden" IsHitTestVisible="False"/>
          <ContentControl x:Name="PageHost" Focusable="False"/>
        </Grid>
      </Grid>
      <StatusBar x:Name="StatusBar" Grid.Row="2" Style="{DynamicResource Shell.StatusBar}" AutomationProperties.AutomationId="StatusBar">
        <StatusBarItem Style="{DynamicResource Shell.StatusBarItem}">
        <DockPanel Margin="40,0,4,0">
          <StackPanel x:Name="StatusRight" DockPanel.Dock="Right" Orientation="Horizontal" FlowDirection="RightToLeft"/>
          <Grid x:Name="StatusLeft"/>
        </DockPanel>
        </StatusBarItem>
      </StatusBar>
      <Border x:Name="Frame" Grid.RowSpan="3" BorderBrush="{DynamicResource B.Border.Default}" BorderThickness="1" IsHitTestVisible="False"/>
    </Grid>
  </Border>
</Window>
'@
}

# 편집할 때와 읽을 때의 제목 여섯 단계는 같은 글꼴·굵기·줄 높이를 쓴다. 문단에만 바깥 여백이 있다.
function Add-WtHeadingStyles($Styles) {
    $parents=0,1,2,2,4,5
    $margins=@(@(24,12),@(24,8),@(16,8),@(16,4))
    foreach ($level in 1..6) {
        $parent=$parents[$level-1]
        $paragraph=[Windows.Style]::new([Windows.Documents.Paragraph],$Styles["Md.H$parent"])
        $boxBase=if ($parent) { "Memo.IslandH$parent" } else { 'Memo.Island' }
        $box=[Windows.Style]::new([Windows.Controls.TextBox],$Styles[$boxBase])
        foreach ($style in $paragraph,$box) {
            $token="F.Memo.H$level"
            $style.Setters.Add([Windows.Setter]::new([Windows.Documents.TextElement]::FontSizeProperty,[Windows.DynamicResourceExtension]::new($token)))
            $style.Setters.Add([Windows.Setter]::new([Windows.Documents.TextElement]::FontWeightProperty,[Windows.DynamicResourceExtension]::new("$token.Weight")))
            $style.Setters.Add([Windows.Setter]::new([Windows.Documents.Block]::LineHeightProperty,[Windows.DynamicResourceExtension]::new("$token.LineHeight")))
            if ($level -eq 6) {
                $style.Setters.Add([Windows.Setter]::new([Windows.Documents.TextElement]::ForegroundProperty,[Windows.DynamicResourceExtension]::new('B.SubText')))
            }
        }
        if ($level -le $margins.Count) {
            $top,$bottom=$margins[$level-1]
            $paragraph.Setters.Add([Windows.Setter]::new([Windows.Documents.Block]::MarginProperty,[Windows.Thickness]::new(0,$top,0,$bottom)))
        }
        $Styles["Md.H$level"]=$paragraph
        $Styles["Memo.IslandH$level"]=$box
    }
}

function Get-WtStyleDictionary([ValidateSet('Base','Calendar','Table','Document','Ledger','Find','Editor','All')][string]$Group='All') {
    if (-not $script:styles) {
        foreach ($targetType in [Windows.FrameworkElement], [Windows.FrameworkContentElement]) {
            if ([Windows.Controls.ToolTipService]::InitialShowDelayProperty.GetMetadata($targetType).DefaultValue -ne 400) {
                [Windows.Controls.ToolTipService]::InitialShowDelayProperty.OverrideMetadata($targetType, [Windows.FrameworkPropertyMetadata]::new(400))
            }
            if ([Windows.Controls.ToolTipService]::BetweenShowDelayProperty.GetMetadata($targetType).DefaultValue -ne 100) {
                [Windows.Controls.ToolTipService]::BetweenShowDelayProperty.OverrideMetadata($targetType, [Windows.FrameworkPropertyMetadata]::new(100))
            }
        }
        $script:styles = [Windows.Markup.XamlReader]::Parse($script:styleParts.Base.Replace('{NS}', $script:ns))
        # 한 줄 입력 칸에 Tab으로 들어가면 글 전체를 고른다(Select-WtInputOnTab). Input을 바탕으로 한 스타일(시각 · 제목 칸 등)도 같이 받는다.
        # XAML의 EventSetter는 코드 숨김 메서드 이름만 받으므로 스타일을 처음 쓰기 전에 여기서 단다
        $script:styles['Input'].Setters.Add([Windows.EventSetter]::new([Windows.UIElement]::GotKeyboardFocusEvent,
            [Windows.Input.KeyboardFocusChangedEventHandler]{ param($s, $e) Select-WtInputOnTab $s $e }))
        # 표 칸의 말풍선은 글이 말줄임됐을 때만 연다. 줄마다 처리기를 만들지 않게 스타일에 한 번 단다(Task.Text를 바탕으로 한 스타일도 같이 받는다)
        $script:styles['Task.Text'].Setters.Add([Windows.EventSetter]::new([Windows.FrameworkElement]::ToolTipOpeningEvent,
            [Windows.Controls.ToolTipEventHandler]{ param($s, $e) if (-not (Test-WtTextClipped $s)) { $e.Handled = $true } }))
        $script:styles['Table.Cell'].Setters.Add([Windows.EventSetter]::new([Windows.FrameworkElement]::ToolTipOpeningEvent,
            [Windows.Controls.ToolTipEventHandler]{ param($s, $e) if (-not (Test-WtTextClipped $s)) { $e.Handled = $true } }))
        $script:styles['Table.Names'].Setters.Add([Windows.EventSetter]::new([Windows.FrameworkElement]::ToolTipOpeningEvent,
            [Windows.Controls.ToolTipEventHandler]{ param($s, $e) if ([string]$s.ToolTip -ceq $s.Text -and -not (Test-WtTextClipped $s)) { $e.Handled = $true } }))
        Register-WtMenuGuard
        Register-WtInputMenu
    }
    if ($Group -ne 'Base' -and ($Group -eq 'All' -or $script:styleParts[$Group])) {
        $groups = if ($Group -eq 'All') { 'Calendar','Table','Document','Ledger','Find','Editor' }
            elseif ($Group -eq 'Ledger') { 'Table','Ledger' } else { $Group }
        foreach ($name in $groups) {
            if ($script:styleParts[$name]) {
                # 기존 사전에 바로 더해야 StaticResource와 공통 EventSetter가 같은 객체를 가리킨다.
                $options=[Xaml.XamlObjectWriterSettings]::new()
                $options.RootObjectInstance=$script:styles
                $source=[IO.StringReader]::new($script:styleParts[$name].Replace('{NS}', $script:ns))
                try {
                    $reader=[Xaml.XamlXmlReader]::new($source,[Windows.Markup.XamlReader]::GetWpfSchemaContext())
                    $writer=[Xaml.XamlObjectWriter]::new($reader.SchemaContext,$options)
                    [Xaml.XamlServices]::Transform($reader,$writer)
                    if ($name -eq 'Editor') { Add-WtHeadingStyles $script:styles }
                    $script:styleParts[$name]=$null
                } finally { $source.Dispose() }
            }
        }
    }
    $script:styles
}

# 한 줄 글(TextBlock)이 칸보다 길어 말줄임됐는지. 글에 줄바꿈이 있으면 둘째 줄부터 가려지므로 잘린 것으로 본다
function Test-WtTextClipped($Text) {
    if (-not $Text.Text) { return $false }
    if ($Text.Text.Contains("`n")) { return $true }
    $face = [Windows.Media.Typeface]::new($Text.FontFamily, $Text.FontStyle, $Text.FontWeight, $Text.FontStretch)
    $full = [Windows.Media.FormattedText]::new($Text.Text, [Globalization.CultureInfo]::CurrentUICulture, $Text.FlowDirection, $face, $Text.FontSize, $Text.Foreground, $null,
        [Windows.Media.TextOptions]::GetTextFormattingMode($Text), [Windows.Media.VisualTreeHelper]::GetDpi($Text).PixelsPerDip)
    $full.WidthIncludingTrailingWhitespace -gt $Text.ActualWidth - $Text.Padding.Left - $Text.Padding.Right + 0.5
}

# 갈아 끼우는 화면(탭 화면 · 탭 안 모듈 화면)에 스타일 사전을 둔다. 창의 사전만 쓰면 화면을 떼는 순간 스타일이 풀려
# 스크롤 틀이 새로 만들어지고, 다시 붙였을 때 목록 · 표 · 글 칸이 모두 맨 위로 간다. 화면을 만든 자리에서 한 번 부른다
function Add-WtViewStyles($View) {
    if ($View -isnot [Windows.FrameworkElement]) { return }
    $dictionaries = $View.Resources.MergedDictionaries
    $styles=Get-WtStyleDictionary Base
    if (!$dictionaries.Contains($styles)) { $dictionaries.Add($styles) }
}

# XAML 문자열을 요소로 만든다. 맨 앞 태그에 {NS}를 쓰면 기본 이름공간으로 바뀐다.
function ConvertFrom-WtXaml([string]$Xaml) {
    [Windows.Markup.XamlReader]::Parse($Xaml.Replace('{NS}', $script:ns))
}

# x:Name을 붙인 요소들을 이름 → 요소 사전으로 돌려준다
function Get-WtNamedElements($Root, [string]$Xaml) {
    $map = @{}
    foreach ($m in [regex]::Matches($Xaml, 'x:Name="([A-Za-z0-9_]+)"')) {
        $name = $m.Groups[1].Value
        $map[$name] = $Root.FindName($name)
    }
    $map
}

function Set-WtStyle($Element, [string]$Key) {
    $Element.SetResourceReference([Windows.FrameworkElement]::StyleProperty, $Key)
}

$script:dpCache = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)

# 의존 속성에 테마 리소스를 건다. 예: Set-WtBrush $tb 'Foreground' 'B.SubText'
function Set-WtResource($Element, [string]$Property, [string]$Key) {
    $type = $Element.GetType()
    $cacheKey = "$($type.FullName)|$Property"
    $dp = $null
    if (-not $script:dpCache.TryGetValue($cacheKey, [ref]$dp)) {
        $field = $type.GetField("${Property}Property",
            [Reflection.BindingFlags]'Public, Static, FlattenHierarchy')
        if (-not $field) { throw "$($type.Name)에 $Property 속성이 없습니다." }
        $dp = $field.GetValue($null)
        $script:dpCache[$cacheKey] = $dp
    }
    $Element.SetResourceReference($dp, $Key)
}

function New-WtText([string]$Text, [string]$Style = 'T.Body') {
    $t = [Windows.Controls.TextBlock]::new()
    $t.Text = $Text
    Set-WtStyle $t $Style
    $t
}

# 아이콘 글꼴(Segoe Fluent Icons / MDL2)의 글자 하나
function New-WtIcon([int]$Code) {
    $t = [Windows.Controls.TextBlock]::new()
    $t.Text = [string][char]$Code
    Set-WtStyle $t 'T.Icon'
    $t
}

function New-WtStack([ValidateSet('Vertical', 'Horizontal')][string]$Orientation = 'Vertical', [double]$Gap = 0) {
    $p = [Windows.Controls.StackPanel]::new()
    $p.Orientation = $Orientation
    $p.Tag = $Gap
    $p
}

# 쌓기 패널에 요소를 넣는다. 패널 Tag의 간격만큼 앞에 여백을 둔다.
function Add-WtChild($Panel, $Child) {
    $gap = if ($Panel.Tag -is [double]) { [double]$Panel.Tag } else { 0 }
    if ($Panel.Children.Count -gt 0 -and $gap -gt 0 -and $Child -is [Windows.FrameworkElement]) {
        $m = $Child.Margin
        if ($Panel.Orientation -eq 'Horizontal') {
            $Child.Margin = [Windows.Thickness]::new($m.Left + $gap, $m.Top, $m.Right, $m.Bottom)
        } else {
            $Child.Margin = [Windows.Thickness]::new($m.Left, $m.Top + $gap, $m.Right, $m.Bottom)
        }
    }
    [void]$Panel.Children.Add($Child)
    $Child
}

function New-WtCard {
    $b = [Windows.Controls.Border]::new()
    Set-WtStyle $b 'Card'
    $b
}

# 카드 머리: 제목(+ 개수) 왼쪽, 오른쪽에 링크 버튼 하나 (선택)
function New-WtCardHeader([string]$Title, [string]$Count, [string]$LinkText, [string]$LinkPage) {
    $g = [Windows.Controls.DockPanel]::new()
    $g.LastChildFill = $true
    $g.Margin = [Windows.Thickness]::new(0, 0, 0, 8)
    if ($LinkText) {
        $b = New-WtButton $LinkText -Kind Link
        $b.Tag = $LinkPage
        $b.Add_Click({ param($s, $e) Open-WtPage -Id $s.Tag })
        [Windows.Controls.DockPanel]::SetDock($b, 'Right')
        [void]$g.Children.Add($b)
    }
    # PowerShell 변수는 대소문자를 가리지 않는다: $title로 쓰면 [string]$Title에 들어가 글자로 바뀐다
    $head = New-WtText $Title 'T.H2'
    if ($Count) {
        $run = [Windows.Documents.Run]::new("  $Count")
        $run.FontWeight = 'Normal'
        $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'B.SubText')
        $head.Inlines.Add($run)
    }
    $head.VerticalAlignment = 'Center'
    [void]$g.Children.Add($head)
    $g
}

# 탭 안 모듈(Register-WtPart)의 모듈 줄 하나: 아이콘 + 이름. 고른 줄은 선택 바탕 + 왼쪽 막대 (디자인 8절 업무)
function New-WtPartRow([string]$Title, [int]$Icon) {
    $row = [Windows.Controls.RadioButton]::new()
    Set-WtStyle $row 'Part.Row'
    $dock = [Windows.Controls.DockPanel]::new()
    $glyph = New-WtIcon $Icon
    Set-WtResource $glyph 'Foreground' 'B.Text.Secondary'
    $glyph.Margin = [Windows.Thickness]::new(0, 0, 12, 0)
    [Windows.Controls.DockPanel]::SetDock($glyph, 'Left')
    $label = New-WtText $Title 'T.Body'
    $label.TextWrapping = 'NoWrap'
    $label.TextTrimming = 'CharacterEllipsis'
    $label.VerticalAlignment = 'Center'
    foreach ($x in @($glyph, $label)) { [void]$dock.Children.Add($x) }
    $row.Content = $dock
    [Windows.Automation.AutomationProperties]::SetName($row, $Title)
    $row
}

# 모듈 목록의 맨 위 줄: 모듈 이름 + 개수(선택), 오른쪽에 단추들(선택, 준 순서대로 · 사이 4). 개수는 돌려준 Count.Text로 바꾼다
function New-WtPartListHead([string]$Title, [object[]]$Buttons = @(), [string]$Count = '') {
    $root = [Windows.Controls.DockPanel]::new()
    Set-WtStyle $root 'Part.ListHead'
    $label = New-WtText $Title 'T.H2'
    if ($Buttons.Count) {
        $side = New-WtStack Horizontal 4
        $side.VerticalAlignment = 'Center'
        foreach ($button in $Buttons) { $button.VerticalAlignment = 'Center'; [void](Add-WtChild $side $button) }
        [Windows.Controls.DockPanel]::SetDock($side, 'Right')
        [void]$root.Children.Add($side)
        $label.Margin = [Windows.Thickness]::new(0, 0, 8, 0)
    }
    $label.TextWrapping = 'NoWrap'
    $label.TextTrimming = 'CharacterEllipsis'
    $label.VerticalAlignment = 'Center'
    $run = [Windows.Documents.Run]::new($(if ($Count) { "  $Count" } else { '' }))
    $run.FontWeight = 'Normal'
    $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'B.Text.Tertiary')
    $label.Inlines.Add($run)
    [void]$root.Children.Add($label)
    @{ Root = $root; Title = $label; Count = $run }
}

# 버튼. $Kind: Default · Primary · Danger · Icon · Link
function New-WtButton([string]$Text, [string]$Kind = 'Default', [int]$Icon = 0, [string]$ToolTip) {
    $b = [Windows.Controls.Button]::new()
    switch ($Kind) {
        'Primary' { Set-WtStyle $b 'Btn.Primary' }
        'Danger' { Set-WtStyle $b 'Btn.Danger' }
        'Icon' { Set-WtStyle $b 'Btn.Icon' }
        'Link' { Set-WtStyle $b 'Btn.Link' }
        default { Set-WtStyle $b 'Btn' }
    }
    $b.Content = New-WtButtonContent $Text $Icon
    if ($ToolTip) { $b.ToolTip = $ToolTip }
    $b
}

# 버튼 안 내용: 아이콘 + 글자 (둘 중 하나만 있어도 됨). 누른 뒤 글자를 바꿀 때도 쓴다 (예: 복사 → 복사됨)
function New-WtButtonContent([string]$Text, [int]$Icon = 0) {
    if ($Icon -and $Text) {
        $row = New-WtStack Horizontal 8
        [void](Add-WtChild $row (New-WtIcon $Icon))
        $label = [Windows.Controls.TextBlock]::new()
        $label.Text = $Text
        $label.VerticalAlignment = 'Center'
        [void](Add-WtChild $row $label)
        return $row
    }
    if ($Icon) { return New-WtIcon $Icon }
    $Text
}

# 나눔 버튼: 여러 개 중 하나를 고르는 버튼 묶음 (예: 미리보기 | 원문, 작게 | 보통 | 크게)
# $Options: @(@('값', '글'), ...). 고르면 & $OnChange '값'. $Group은 화면 안에서 겹치지 않는 이름. -Stretch면 놓인 폭을 같은 폭으로 나눈다
function New-WtSegmented([object[]]$Options, [string]$Selected, [string]$Group, [scriptblock]$OnChange, [switch]$Stretch) {
    $box = [Windows.Controls.Border]::new()
    Set-WtStyle $box 'Seg.Box'
    $box.HorizontalAlignment = if ($Stretch) { 'Stretch' } else { 'Left' }
    $row = if ($Stretch) { [Windows.Controls.Primitives.UniformGrid]@{ Rows = 1 } } else { New-WtStack Horizontal }
    foreach ($o in $Options) {
        $rb = [Windows.Controls.RadioButton]::new()
        Set-WtStyle $rb 'Seg'
        $rb.GroupName = $Group
        $rb.Content = $o[1]
        $rb.Tag = @{ Value = $o[0]; OnChange = $OnChange }
        $rb.IsChecked = ($o[0] -eq $Selected)
        $rb.Add_Checked({ param($s, $e) & $s.Tag.OnChange $s.Tag.Value })
        [void](Add-WtChild $row $rb)
    }
    $box.Child = $row
    $box
}

# 검색 칸: 돋보기 + 비어 있을 때 안내 글. @{ Root = 화면에 넣을 요소; Box = TextBox } 를 돌려준다
# -Compact: 머리줄에 넣는 높이 28 칸
function New-WtSearchBox([string]$Hint = '검색', [switch]$Compact) {
    $g = [Windows.Controls.Grid]::new()
    $box = [Windows.Controls.TextBox]::new()
    Set-WtStyle $box 'Input'
    if ($Compact) { Set-WtResource $box 'MinHeight' 'F.Height.Compact'; Set-WtResource $box 'Height' 'F.Height.Compact' }
    $box.Padding = [Windows.Thickness]::new(32, 0, 10, 0)
    $icon = New-WtIcon 0xE721
    Set-WtResource $icon 'Foreground' 'B.Text.Tertiary'
    Set-WtResource $icon 'FontSize' 'F.Body'
    $icon.HorizontalAlignment = 'Left'
    $icon.Margin = [Windows.Thickness]::new(10, 0, 0, 0)
    $icon.IsHitTestVisible = $false
    $hintText = New-WtText $Hint 'T.Sub'   # $hint로 쓰면 [string]$Hint와 같은 변수가 된다
    $hintText.VerticalAlignment = 'Center'
    $hintText.Margin = [Windows.Thickness]::new(32, 0, 0, 0)
    Set-WtResource $hintText 'Foreground' 'B.Text.Tertiary'
    Set-WtResource $hintText 'FontSize' 'F.Body'
    $hintText.IsHitTestVisible = $false
    $box.Tag = $hintText
    $box.Add_TextChanged({ param($s, $e) $s.Tag.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' } })
    [void]$g.Children.Add($box)
    [void]$g.Children.Add($icon)
    [void]$g.Children.Add($hintText)
    @{ Root = $g; Box = $box }
}

# ---- 찾기 · 바꾸기 막대 (메모 · 작업계획서)
# 위 줄: 찾기 칸 · Aa · .* · 개수 · 이전 · 다음 · 닫기, 아래 줄: 바꾸기 칸 · 바꾸기 · 모두 바꾸기. 처음에는 숨어 있다.
# 모양과 옵션 기억만 여기 있고 누르기 · 치기는 부르는 쪽이 붙인다. -Setting: 옵션을 기억할 설정의 앞 글(<앞 글>.case · .regex), -IdPrefix: 옵션 단추의 자동화 Id 앞 글
function New-WtFindBar([string]$Setting, [string]$IdPrefix) {
    [void](Get-WtStyleDictionary Find)
    $bar = [Windows.Controls.Border]::new()
    Set-WtStyle $bar 'Find.Bar'
    [Windows.Input.FocusManager]::SetIsFocusScope($bar, $true)
    $bar.Visibility = 'Collapsed'
    $rows = New-WtStack Vertical 8

    [Windows.Controls.Grid]::SetIsSharedSizeScope($rows, $true)
    $top = [Windows.Controls.Grid]::new()
    $top.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
    $actions = [Windows.Controls.ColumnDefinition]::new(); $actions.Width = 'Auto'; $actions.SharedSizeGroup = 'FindActions'
    $top.ColumnDefinitions.Add($actions)
    $optionsColumn = [Windows.Controls.ColumnDefinition]::new(); $optionsColumn.Width = 'Auto'
    $top.ColumnDefinitions.Insert(1, $optionsColumn)
    $options = New-WtStack Horizontal 4
    Set-WtStyle $options 'Find.Options'
    $options.VerticalAlignment = 'Center'
    # 여백까지 든 폭을 ActualWidth 의존 속성으로 알리는 칸. ColumnDefinition.ActualWidth는 변경 알림이 없다.
    $optionSlot = [Windows.Controls.Grid]::new()
    [Windows.Controls.Grid]::SetColumn($optionSlot, 1)
    [void]$optionSlot.Children.Add($options)
    [void]$top.Children.Add($optionSlot)
    $case = New-WtFindOption $Setting 'case' 'Aa' '대소문자 구분' "$IdPrefix-Case" 'Alt+C'
    $regex = New-WtFindOption $Setting 'regex' '.*' '정규식' "$IdPrefix-Regex" 'Alt+R'
    foreach ($option in $case, $regex) { [void](Add-WtChild $options $option) }
    $topActions = New-WtStack Horizontal
    # 두 줄의 단추 칸은 폭을 같이 쓴다(아래 줄이 더 넓다). 위 줄도 오른쪽에 붙여 닫기와 「모두 바꾸기」의 오른쪽 끝을 맞춘다(11-22 실사용 18)
    $topActions.HorizontalAlignment = 'Right'
    [Windows.Controls.Grid]::SetColumn($topActions, 2)
    [void]$top.Children.Add($topActions)
    $close = New-WtButton '' -Kind Icon -Icon 0xE711 -ToolTip '닫기 (Esc)'
    $next = New-WtButton '' -Kind Icon -Icon 0xE74B -ToolTip '다음 찾기 (Enter · F3)'
    $prev = New-WtButton '' -Kind Icon -Icon 0xE74A -ToolTip '이전 찾기 (Shift+Enter · Shift+F3)'
    $count = New-WtText '' 'T.Sub'
    $count.VerticalAlignment = 'Center'
    $count.Margin = [Windows.Thickness]::new(8, 0, 8, 0)
    foreach ($c in $count, $prev, $next, $close) { [void](Add-WtChild $topActions $c) }
    $sb = New-WtSearchBox '찾기'
    [void]$top.Children.Add($sb.Root)
    [void](Add-WtChild $rows $top)

    $low = [Windows.Controls.Grid]::new()
    $low.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
    $actions = [Windows.Controls.ColumnDefinition]::new(); $actions.Width = 'Auto'; $actions.SharedSizeGroup = 'FindActions'
    $low.ColumnDefinitions.Add($actions)
    $space = [Windows.Controls.ColumnDefinition]::new()
    $space.Width = [Windows.GridLength]::new(0)
    [void][Windows.Data.BindingOperations]::SetBinding($space, [Windows.Controls.ColumnDefinition]::WidthProperty,
        [Windows.Data.Binding]@{ Source = $optionSlot; Path = 'ActualWidth' })
    $low.ColumnDefinitions.Insert(1, $space)
    $lowActions = New-WtStack Horizontal
    [Windows.Controls.Grid]::SetColumn($lowActions, 2)
    [void]$low.Children.Add($lowActions)
    $all = New-WtButton '모두 바꾸기' -ToolTip '찾은 것을 모두 바꿉니다'
    $one = New-WtButton '바꾸기' -ToolTip '고른 곳을 바꾸고 다음을 찾습니다 (Enter)'
    $one.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    $all.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    foreach ($c in $one, $all) {
        [void](Add-WtChild $lowActions $c)
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($c, $true)
    }
    $replaceRoot = [Windows.Controls.Grid]::new()
    $rep = [Windows.Controls.TextBox]::new()
    Set-WtStyle $rep 'Input'
    $hint = New-WtText '바꿀 글' 'Input.Hint'
    $rep.Tag = $hint
    $rep.Add_TextChanged({ param($s, $e) $s.Tag.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' } })
    [void]$replaceRoot.Children.Add($rep)
    [void]$replaceRoot.Children.Add($hint)
    $rep.ToolTip = '바꿀 글'
    [void]$low.Children.Add($replaceRoot)
    [void](Add-WtChild $rows $low)
    $bar.Child = $rows
    $validation = [Windows.Data.Binding]::new('Value')
    $validation.Source = [pscustomobject]@{ Value = '' }
    $find = @{ Bar = $bar; Rows = $rows; Query = $sb.Box; QueryRoot = $sb.Root; Count = $count; ReplaceRow = $low; Replace = $rep; ReplaceRoot = $replaceRoot
        Case = $case; Regex = $regex; Prev = $prev; Next = $next; Close = $close; One = $one; All = $all; Error = ''
        Total = 0; ReplaceTips = @($one.ToolTip, $all.ToolTip)
        Validation = $sb.Box.SetBinding([Windows.FrameworkElement]::UidProperty, $validation) }
    Update-WtFindBarButtons $find
    $find
}

function New-WtFindOption([string]$Setting, [string]$Option, [string]$Text, [string]$Name, [string]$Id, [string]$Key) {
    $button = [Windows.Controls.Primitives.ToggleButton]::new()
    Set-WtStyle $button 'Find.Option'
    $button.Content = $Text; $button.ToolTip = "$Name ($Key)"
    [Windows.Automation.AutomationProperties]::SetAutomationId($button, $Id)
    [Windows.Automation.AutomationProperties]::SetName($button, $Name)
    $button.IsChecked = (Get-WtSetting "$Setting.$Option") -eq $true
    $button.Tag = @{ Setting = "$Setting.$Option"; Option = $Option }
    $button.Add_Checked({ param($s, $e) if (-not $s.Tag.Syncing) { Set-WtSetting $s.Tag.Setting $true } })
    $button.Add_Unchecked({ param($s, $e) if (-not $s.Tag.Syncing) { Set-WtSetting $s.Tag.Setting $false } })
    $button
}

# 찾기 칸의 오류(식이 틀림 · 시간 한도). 빈 글이면 지운다
function Set-WtFindBarError($Find, [string]$Reason = '') {
    $Find.Error = $Reason
    Update-WtFindBarButtons $Find
    Set-WtStyle $Find.Count $(if ($Reason) { 'T.Error' } else { 'T.Sub' })
    if ($Reason) {
        [Windows.Controls.Validation]::MarkInvalid($Find.Validation,
            [Windows.Controls.ValidationError]::new([Windows.Controls.ExceptionValidationRule]::new(), $Find.Validation, $Reason, $null))
        $Find.Query.Padding = [Windows.Thickness]::new(32, 0, 32, 0)
        $Find.Count.Text = '식 오류'
        $Find.Count.ToolTip = $Reason
    } else {
        [Windows.Controls.Validation]::ClearInvalid($Find.Validation)
        $Find.Query.Padding = [Windows.Thickness]::new(32, 0, 10, 0)
        $Find.Count.ToolTip = $null
    }
}

# 바꾸기 단추 둘: 찾은 것이 없거나 식이 틀리면 끈다. -Blocked: 그 밖에 바꿀 수 없는 이유
function Update-WtFindBarButtons($Find, [string]$Blocked = '') {
    $reason = if ($Find.Error) { '찾기 식을 고치면 바꿀 수 있습니다.' } elseif ($Blocked) { $Blocked } elseif ($Find.Total -le 0) { '찾은 것이 없습니다.' } else { $null }
    $i = 0
    foreach ($button in $Find.One, $Find.All) {
        $button.IsEnabled = -not [bool]$reason
        $button.ToolTip = if ($reason) { $reason } else { $Find.ReplaceTips[$i] }
        $i++
    }
}

# 찾다가 난 오류 가운데 식 탓인 것의 이유(한국어 한 문장). 식 탓이 아니면 $null
function Get-WtFindProblem([Exception]$Problem) {
    while ($Problem.InnerException) { $Problem = $Problem.InnerException }
    if ($Problem -is [Text.RegularExpressions.RegexMatchTimeoutException]) { return '식이 너무 오래 걸립니다. 식을 좁히세요.' }
    if ($Problem -isnot [Text.RegularExpressions.RegexParseException]) { return }
    switch ([string]$Problem.Error) {
        'InsufficientClosingParentheses' { return '닫는 괄호 )가 모자랍니다.' }
        'InsufficientOpeningParentheses' { return '여는 괄호 (가 모자랍니다.' }
        'UnterminatedBracket' { return '[ ]의 닫는 ]가 없습니다.' }
        'QuantifierAfterNothing' { return '반복(* + ? {})할 글자가 앞에 없습니다.' }
        'UnescapedEndingBackslash' { return '끝의 \가 혼자 있습니다.' }
    }
    '정규식을 확인하세요. ({0}번째 글자 근처)' -f $Problem.Offset
}

# .NET 바꾸기 표기와 sed의 \1~\9, \n, \t, \\를 함께 받는다. 알 수 없는 역슬래시는 그대로 둔다.
function ConvertTo-WtRegexReplacement([string]$Text) {
    $sb = [Text.StringBuilder]::new()
    for ($i = 0; $i -lt $Text.Length; $i++) {
        $c = $Text[$i]
        if ($c -ne '\' -or $i + 1 -ge $Text.Length) { [void]$sb.Append($c); continue }
        $i++; $c = $Text[$i]
        switch -CaseSensitive ($c) {
            { $_ -ge '1' -and $_ -le '9' } { [void]$sb.Append('${').Append($c).Append('}') }
            'n' { [void]$sb.Append("`n") }
            't' { [void]$sb.Append("`t") }
            '\' { [void]$sb.Append('\') }
            default { [void]$sb.Append('\').Append($c) }
        }
    }
    $sb.ToString()
}

# 막대에 포커스가 있을 때 Alt+C · Alt+R로 옵션을 바꾼다. 처리했으면 $true
function Invoke-WtFindOptionKey($Find, $Key, $Modifiers) {
    if ($Modifiers -ne [Windows.Input.ModifierKeys]::Alt -or -not $Find.Bar.IsKeyboardFocusWithin) { return $false }
    $button = switch ([string]$Key) { 'C' { $Find.Case }; 'R' { $Find.Regex } }
    if (-not $button) { return $false }
    $button.IsChecked = -not $button.IsChecked
    $true
}
Export-ModuleMember -Function New-WtFindBar, Set-WtFindBarError, Update-WtFindBarButtons, Get-WtFindProblem, ConvertTo-WtRegexReplacement, Invoke-WtFindOptionKey

# 작은 칩 표시. $Bg/$Fg는 테마 리소스 이름 (예: 'Att.WorkBg', 'Att.Work')
function New-WtTag([string]$Text, [string]$Bg = 'Bg.Selected', [string]$Fg = 'Accent.Text', [int]$Icon = 0) {
    $b = [Windows.Controls.Border]::new()
    Set-WtStyle $b 'Chip'
    $b.VerticalAlignment = 'Center'
    $b.HorizontalAlignment = 'Left'
    Set-WtResource $b 'Background' "B.$Bg"
    $row = New-WtStack Horizontal 4
    if ($Icon) {
        $i = New-WtIcon $Icon
        Set-WtResource $i 'FontSize' 'F.Small'
        Set-WtResource $i 'Foreground' "B.$Fg"
        [void](Add-WtChild $row $i)
    }
    $t = New-WtText $Text 'T.Sub'
    Set-WtResource $t 'Foreground' "B.$Fg"
    $t.FontWeight = 'Normal'
    $t.TextWrapping = 'NoWrap'
    [void](Add-WtChild $row $t)
    $b.Child = $row
    $b
}

# 조건 칩: 텍스트 + 오른쪽 20×24 삭제 영역. 호출자는 Remove.Click에 해제 동작을 붙인다. -Open이면 글도 단추(Open)다. 긴 글을 줄이려면 -Open이나 -Trim
function New-WtFilterChip([string]$Text, [switch]$Open, [switch]$Trim) {
    $root = [Windows.Controls.Border]::new()
    Set-WtStyle $root 'Chip.Filter'
    $layers = [Windows.Controls.Grid]::new()
    $outline = [Windows.Controls.Border]::new()
    Set-WtResource $outline 'CornerRadius' 'F.Radius.Control'
    Set-WtResource $outline 'BorderBrush' 'B.Border.Default'
    $outline.BorderThickness = [Windows.Thickness]::new(1)
    $outline.IsHitTestVisible = $false
    [void]$layers.Children.Add($outline)
    $row = New-WtStack Horizontal $(if ($Open) { 0 } else { 4 })
    $label = New-WtText $Text 'T.Sub'
    Set-WtResource $label 'Foreground' 'B.Text.Primary'
    $label.VerticalAlignment = 'Center'
    $label.TextWrapping = 'NoWrap'
    $button = $null
    if ($Open -or $Trim) { $label.TextTrimming = 'CharacterEllipsis'; $label.MaxWidth = 288 }
    if ($Open) {
        $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Chip.Open'; $button.Content = $label
        [Windows.Automation.AutomationProperties]::SetName($button, $Text)
        [void](Add-WtChild $row $button)
    } else {
        $row.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
        [void](Add-WtChild $row $label)
    }
    $remove = [Windows.Controls.Button]::new()
    Set-WtStyle $remove 'Chip.Remove'
    $remove.ToolTip = $Text
    [Windows.Automation.AutomationProperties]::SetName($remove, $Text)
    [void](Add-WtChild $row $remove)
    [void]$layers.Children.Add($row)
    $root.Child = $layers
    @{ Root = $root; Remove = $remove; Open = $button }
}

# 화면 맨 위: 작은 설명(선택) + 큰 제목 + 오른쪽 요소(선택)
function New-WtPageHeader([string]$Title, [string]$Sub, $Right) {
    $d = [Windows.Controls.DockPanel]::new()
    $d.Margin = [Windows.Thickness]::new(8, 12, 8, 12)
    if ($Right) {
        [Windows.Controls.DockPanel]::SetDock($Right, 'Right')
        $Right.VerticalAlignment = 'Bottom'
        [void]$d.Children.Add($Right)
    }
    $col = New-WtStack Vertical 4
    if ($Sub) { [void](Add-WtChild $col (New-WtText $Sub 'T.Sub')) }
    [void](Add-WtChild $col (New-WtText $Title 'T.Title'))
    [void]$d.Children.Add($col)
    $d
}

# 화면 하나의 바깥 틀: 스크롤 + 안쪽 여백. 돌려준 패널에 내용을 넣는다.
# -Fill: 바깥 스크롤 없이 창 높이를 채운다. 목록 · 본문처럼 스스로 스크롤하는 요소가 있는 화면에 쓴다.
#        돌려준 DockPanel에 머리글을 Top으로 붙이고, 마지막에 넣은 요소가 남는 공간을 채운다.
function New-WtPage([switch]$Fill) {
    if ($Fill) {
        $dock = [Windows.Controls.DockPanel]::new()
        $dock.LastChildFill = $true
        return @{ Root = $dock; Panel = $dock }
    }
    $sv = [Windows.Controls.ScrollViewer]::new()
    $sv.VerticalScrollBarVisibility = 'Auto'
    $sv.HorizontalScrollBarVisibility = 'Disabled'
    $sv.Focusable = $false
    $panel = New-WtStack Vertical 8
    $sv.Content = $panel
    @{ Root = $sv; Panel = $panel }
}

# 화면 스크롤 안에 든 가로 전용 스크롤(표 · 도면)이나 세로 스크롤을 끈 목록이 세로 휠을 먹지 않게 바깥으로 다시 올린다.
# Shift+휠은 넘칠 때 가로로 옮긴다. 스스로 세로 스크롤하는 목록에는 걸지 않는다. 같은 방식: Markdown.psm1 Invoke-WtMdTableWheel
$script:wheelRelaying = $false
function Enable-WtParentMouseWheel($Control) {
    $Control.Add_PreviewMouseWheel({
        param($s, $e)
        if ($script:wheelRelaying) { return }
        # 펼친 목록(Popup) 안의 휠은 그 목록이 쓴다
        $src = $e.OriginalSource -as [Windows.DependencyObject]
        if ($src -and -not [object]::ReferenceEquals([Windows.PresentationSource]::FromDependencyObject($src), [Windows.PresentationSource]::FromVisual($s))) { return }
        $sv = $s -as [Windows.Controls.ScrollViewer]
        if ([Windows.Input.Keyboard]::Modifiers -eq 'Shift' -and $sv -and $sv.ScrollableWidth -gt 0) {
            $sv.ScrollToHorizontalOffset($sv.HorizontalOffset - $e.Delta / 120 * 48)
            $e.Handled = $true; return
        }
        $vis = [Windows.Controls.ScrollViewer]::GetVerticalScrollBarVisibility($s)
        if ($sv) { $vis = $sv.VerticalScrollBarVisibility }
        if ($vis -ne 'Disabled' -and $sv -and $sv.ScrollableHeight -gt 0) { return }
        $up = [Windows.Media.VisualTreeHelper]::GetParent($s)
        while ($up -and $up -isnot [Windows.UIElement]) { $up = [Windows.Media.VisualTreeHelper]::GetParent($up) }
        if (-not $up) { return }
        $e.Handled = $true
        $a = [Windows.Input.MouseWheelEventArgs]::new($e.MouseDevice, $e.Timestamp, $e.Delta)
        $a.RoutedEvent = [Windows.UIElement]::MouseWheelEvent
        $a.Source = $s
        $script:wheelRelaying = $true
        try { $up.RaiseEvent($a) } finally { $script:wheelRelaying = $false }
    })
}

# 비어 있음 안내: 가운데에 한 줄(T.Sub) + 행동 버튼. 버튼이 여럿이면 한 줄에 사이 8. 글 · 보이기는 돌려준 Root · Text로 탭이 바꾼다
# 버튼 하나는 줄로 감싸지 않는다(그 버튼을 숨기면 위 간격 12도 같이 빠진다)
function New-WtEmptyState([string]$Text, [object[]]$Buttons) {
    $root = New-WtStack Vertical 12
    $root.HorizontalAlignment = 'Center'; $root.VerticalAlignment = 'Center'
    $label = New-WtText $Text 'T.Sub'; $label.HorizontalAlignment = 'Center'
    [void](Add-WtChild $root $label)
    if ($Buttons.Count -eq 1) { $Buttons[0].HorizontalAlignment = 'Center'; [void](Add-WtChild $root $Buttons[0]) }
    elseif ($Buttons.Count) {
        $row = New-WtStack Horizontal 8; $row.HorizontalAlignment = 'Center'
        foreach ($button in $Buttons) { [void](Add-WtChild $row $button) }
        [void](Add-WtChild $root $row)
    }
    @{ Root = $root; Text = $label }
}

$script:ko = [Globalization.CultureInfo]::GetCultureInfo('ko-KR')

<#
화면에 보이는 날짜 글은 여기 한 곳에서 만든다. 모양을 바꾸면 모든 탭이 따라 바뀐다(디자인 4절 「날짜 표기」).
  Format-WtDate $날 -Kind text    제목 · 문장     12월 22일 화요일
  Format-WtDate $날 -Kind table   표 · 목록 줄    12-22 (화), 다른 해는 2025-12-22
  Format-WtDate $날 -Kind memo    메모 목록       오늘 14:05 · 올해 12-22 · 그 전 25-12-27
  Format-WtDate $날 '서식'        서식 그대로(한국어). 달 머리글 'yyyy년 M월' · 요일만 'ddd'
  -End 날   여러 날(끝이 같은 날이면 하루로 쓴다). text 11월 3일 ~ 6일(바뀐 달 · 해만 더 쓴다), table 12-02 ~ 12-05
  -Time     시각을 붙인다. text 12월 22일 화요일 14:05, table 12-22 14:05(요일 없음)
  -Year     auto = 올해가 아니면 해를 쓴다(여러 날은 한쪽만 올해가 아니어도 양쪽에) · none = 쓰지 않는다.
            생략하면 table은 auto, text는 none이다. 표 머리에 해가 보이는 표는 none을 준다
입력 칸 · 저장 값은 이 함수가 아니라 ConvertTo-WtDateText(yyyy-MM-dd)를 쓴다.
#>
function Format-WtDate {
    [CmdletBinding(DefaultParameterSetName = 'Format')]
    param(
        [Parameter(Mandatory, Position = 0)][datetime]$Date,
        [Parameter(Mandatory, Position = 1, ParameterSetName = 'Format')][string]$Format,
        [Parameter(Mandatory, ParameterSetName = 'Kind')][ValidateSet('text', 'table', 'memo')][string]$Kind,
        [Parameter(ParameterSetName = 'Kind')][Nullable[datetime]]$End,
        [Parameter(ParameterSetName = 'Kind')][switch]$Time,
        [Parameter(ParameterSetName = 'Kind')][switch]$Short,
        [Parameter(ParameterSetName = 'Kind')][ValidateSet('auto', 'none')][string]$Year,
        [Parameter(ParameterSetName = 'Kind')][datetime]$Today = [datetime]::Today
    )
    if (-not $Kind) { return $Date.ToString($Format, $script:ko) }
    if ($Kind -eq 'memo') {
        return $Date.ToString($(if ($Date.Date -eq $Today.Date -and $Short) { 'HH:mm' } elseif ($Date.Date -eq $Today.Date) { "'오늘' HH:mm" } elseif ($Date.Year -eq $Today.Year) { 'MM-dd' } else { 'yy-MM-dd' }), $script:ko)
    }
    $range = $null -ne $End -and $End.Date -gt $Date.Date
    $auto = if ($Year) { $Year -eq 'auto' } else { $Kind -eq 'table' }
    $showYear = $auto -and ($Date.Year -ne $Today.Year -or ($range -and $End.Year -ne $Today.Year))
    $clock = if ($Time) { ' HH:mm' } else { '' }
    if ($Kind -eq 'table') {
        $day = if ($showYear) { 'yyyy-MM-dd' } else { 'MM-dd' }
        if ($range) { return "$($Date.ToString("$day$clock", $script:ko)) ~ $($End.ToString("$day$clock", $script:ko))" }
        return $Date.ToString($(if ($showYear -or $Time) { "$day$clock" } else { 'MM-dd (ddd)' }), $script:ko)
    }
    $day = if ($showYear) { 'yyyy년 M월 d일' } else { 'M월 d일' }
    if (-not $range) { return $Date.ToString("$day dddd$clock", $script:ko) }
    $last = if ($End.Year -ne $Date.Year) { 'yyyy년 M월 d일' } elseif ($End.Month -ne $Date.Month) { 'M월 d일' } else { 'd일' }
    "$($Date.ToString("$day$clock", $script:ko)) ~ $($End.ToString("$last$clock", $script:ko))"
}

function Show-WtMessage([string]$Text, [string]$Title = 'WorkTool', [string]$Icon = 'Information') {
    if ($script:messageProbe) { & $script:messageProbe $Text $Title; return }
    [void][Windows.MessageBox]::Show($Text, $Title, 'OK', $Icon)
}

function Confirm-WtYesNo([string]$Text, [string]$Title = 'WorkTool') {
    if ($script:messageProbe) { & $script:messageProbe $Text $Title; return $false }
    [Windows.MessageBox]::Show($Text, $Title, 'YesNo', 'Question') -eq 'Yes'
}

# 오류를 사용자에게 보여 준다. 문구는 그대로 복사해서 알려 줄 수 있게 한다.
function Show-WtError($ErrorRecord, [string]$Where = '') {
    $msg = if ($ErrorRecord -is [Management.Automation.ErrorRecord]) {
        $pos = if ($ErrorRecord.InvocationInfo) { $ErrorRecord.InvocationInfo.PositionMessage } else { '' }
        "$($ErrorRecord.Exception.Message)`n`n위치: $pos"
    } elseif ($ErrorRecord -is [Exception]) {
        "$($ErrorRecord.Message)`n`n$($ErrorRecord.StackTrace)"
    } else { [string]$ErrorRecord }
    Write-WtErrorLog $Where "$msg`n$($ErrorRecord.ScriptStackTrace)"
    if ($Where) { $msg = "[$Where]`n$msg" }
    try { Show-WtMessage $msg 'WorkTool 오류' 'Error' } catch { Write-Host $msg }
}

function New-WtTaskGrid {
    $grid = ConvertFrom-WtXaml @'
<DataGrid {NS} AutoGenerateColumns="False" IsReadOnly="True" CanUserAddRows="False" CanUserDeleteRows="False"
  HeadersVisibility="Column" SelectionMode="Single" SelectionUnit="FullRow" BorderThickness="0" IsSynchronizedWithCurrentItem="False"
  Background="{DynamicResource B.Bg.Surface}" Foreground="{DynamicResource B.Text.Primary}"
  FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Body}"
  RowStyle="{DynamicResource Task.Row}" CellStyle="{DynamicResource Task.Cell}" ColumnHeaderStyle="{DynamicResource Task.Header}"
  GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="{DynamicResource B.Border.Muted}"
  RowHeight="{DynamicResource F.Height.Control}" ColumnHeaderHeight="{DynamicResource F.Height.Control}"
  EnableRowVirtualization="True" EnableColumnVirtualization="True"
  VirtualizingPanel.IsVirtualizingWhenGrouping="True" VirtualizingPanel.VirtualizationMode="Recycling" ScrollViewer.CanContentScroll="True">
  <DataGrid.Columns>
    <DataGridTemplateColumn Header="" Width="60" CanUserSort="False">
      <DataGridTemplateColumn.CellTemplate><DataTemplate>
        <CheckBox Tag="task" Style="{DynamicResource Task.Check}" IsChecked="{Binding Selected, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}"
          IsEnabled="{Binding CanClose}" ToolTip="{Binding CloseHint}" AutomationProperties.Name="{Binding DisplayTitle}"/>
      </DataTemplate></DataGridTemplateColumn.CellTemplate>
    </DataGridTemplateColumn>
    <DataGridTextColumn Header="이름" Binding="{Binding DisplayTitle}" SortMemberPath="DisplayTitle" Width="*" MinWidth="200" />
    <DataGridTextColumn Header="종류" Binding="{Binding KindLabel}" SortMemberPath="KindLabel" Width="72" />
    <DataGridTextColumn Header="창" Binding="{Binding WindowLabel}" SortMemberPath="WindowNumber" Width="72" />
    <DataGridTextColumn Header="상태" Binding="{Binding Status}" SortMemberPath="Status" Width="200" />
  </DataGrid.Columns>
  <DataGrid.GroupStyle><GroupStyle>
    <GroupStyle.ContainerStyle><Style TargetType="GroupItem"><Setter Property="Template"><Setter.Value>
      <ControlTemplate TargetType="GroupItem">
        <Expander Tag="task-group" IsExpanded="True" Style="{DynamicResource Task.Group}">
          <Expander.Header><StackPanel Orientation="Horizontal">
            <CheckBox x:Name="GroupCheck" Tag="group" IsThreeState="True" Style="{DynamicResource Task.GroupCheck}" AutomationProperties.Name="{Binding Name}"/>
            <TextBlock Text="{Binding Name}" Style="{DynamicResource Task.GroupName}"/>
            <TextBlock Text="{Binding ItemCount}" Style="{DynamicResource Task.GroupCount}"/>
          </StackPanel></Expander.Header>
          <ItemsPresenter/>
        </Expander>
      </ControlTemplate>
    </Setter.Value></Setter></Style></GroupStyle.ContainerStyle>
  </GroupStyle></DataGrid.GroupStyle>
</DataGrid>
'@
    # 열은 시각 트리 밖이라 DynamicResource가 듣지 않는다. 스타일 안의 색은 자원 이름으로 남아 테마를 따른다.
    $styles = Get-WtStyleDictionary Table
    $grid.Columns[0].CellStyle = $styles['Task.CheckCell']
    foreach ($column in @($grid.Columns)[1..4]) { $column.ElementStyle = $styles['Task.RowText'] }
    # 그룹 행의 ItemsPresenter가 무한 폭으로 측정돼도 이름 열이 남는 폭을 채운다.
    $grid.Add_SizeChanged({ param($s, $e) $s.Columns[1].Width = [Windows.Controls.DataGridLength]::new([Math]::Max(200, $s.ActualWidth - 60 - 72 - 72 - 200 - 24)) })
    $grid
}

# 카드 한 장을 채우는 화면. 머리줄 · 표 · 아래 줄의 여백은 Card.Head · Card.Body · Card.Foot으로 준다
function New-WtTaskPage {
    $page = New-WtPage -Fill
    $card = New-WtCard
    Set-WtStyle $card 'Panel.Surface'
    $inner = [Windows.Controls.DockPanel]::new()
    $card.Child = $inner
    [void]$page.Panel.Children.Add($card)
    @{ Root = $page.Root; Panel = $inner }
}

# 대화상자 모양은 여기에서만 정한다. 호출자는 본문/버튼과 처리기만 붙인다.
# -Title은 본문 큰 제목이다. 창 제목줄은 Windows 메시지 상자처럼 앱 이름만 써서 같은 글이 두 번 보이지 않게 한다(값 문서 7절 대화상자)
$script:modalOwner = $null   # 지금 떠 있는 고치는 창. 그 위에 띄우는 확인 · 고르기 창은 이 창을 주인으로 둔다
function Show-WtModal($Window) {
    $before = $script:modalOwner; $script:modalOwner = $Window
    try { [void]$Window.ShowDialog() } finally { $script:modalOwner = $before }
}
function New-WtModal([string]$Title) {
    $w = [Windows.Window]::new()
    $w.Title = 'WorkTool'; $w.Width = 480; $w.SizeToContent = 'Height'; $w.ResizeMode = 'NoResize'
    $w.WindowStyle = 'None'; $w.ShowInTaskbar = $false; $w.WindowStartupLocation = 'CenterOwner'
    $owner = if ($script:modalOwner.IsVisible) { $script:modalOwner } else { Get-WtWindow }
    if ($owner -and $owner.IsVisible) { $w.Owner = $owner; $w.Resources.MergedDictionaries.Add($owner.Resources) }
    else { $w.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary Base)) }
    # 창틀(제목 줄 · 닫기 · 바깥 선)은 Modal.Window의 템플릿이 그린다. 닫기 단추에 할 일을 달려고 바로 펼친다
    $w.Style = (Get-WtStyleDictionary Base)['Modal.Window']
    [void]$w.ApplyTemplate()
    $close = $w.Template.FindName('CloseButton', $w)
    $close.Add_Click({ param($s, $e) [Windows.Window]::GetWindow($s).Close() })
    $body = New-WtStack Vertical 12; $body.Margin = [Windows.Thickness]::new(24)
    $heading = New-WtText $Title 'T.Dialog'
    [void](Add-WtChild $body $heading)
    $content = New-WtStack Vertical 8; [void](Add-WtChild $body $content)
    $errorText = New-WtText '' 'T.Sub'; Set-WtResource $errorText Foreground 'B.Danger'
    $errorText.Visibility = 'Collapsed'; [void](Add-WtChild $body $errorText)
    $buttons = New-WtStack Horizontal 8; $buttons.HorizontalAlignment = 'Right'
    $bar = [Windows.Controls.DockPanel]::new()
    $bar.Margin = [Windows.Thickness]::new(0, 12, 0, 0)
    $left = New-WtStack Horizontal 8
    [Windows.Controls.DockPanel]::SetDock($left, 'Left')
    [void]$bar.Children.Add($left)
    [void]$bar.Children.Add($buttons)
    [void](Add-WtChild $body $bar)
    $w.Content = $body
    @{ Window = $w; Heading = $heading; Body = $content; Error = $errorText; Buttons = $buttons; LeftButtons = $left; Close = $close }
}

# 확인 대화상자(apps/design.md 13장): 제목 = 질문, 단추 = [Accept](주 버튼) · [Cancel]. 누른 쪽이 Accept면 $true
function New-WtConfirmDialog([string]$Title, [string]$Message, [string]$Accept = '확인', [string]$Cancel = '취소') {
    $dialog = New-WtModal $Title
    if ($Message) {
        $line = New-WtText $Message
        $line.TextWrapping = 'Wrap'
        [void](Add-WtChild $dialog.Body $line)
    }
    $ok = New-WtButton $Accept -Kind Primary; $ok.IsDefault = $true
    $no = New-WtButton $Cancel; $no.IsCancel = $true
    $dialog.Window.Tag = @{ Accepted = $false; Focus = $ok }
    $ok.Tag = $dialog.Window
    $ok.Add_Click({ param($s, $e) $s.Tag.Tag.Accepted = $true; $s.Tag.DialogResult = $true })
    [void](Add-WtChild $dialog.Buttons $ok)
    [void](Add-WtChild $dialog.Buttons $no)
    $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Focus.Focus() })
    $dialog.Accept = $ok; $dialog.Cancel = $no
    $dialog
}

function Show-WtConfirm([string]$Title, [string]$Message, [string]$Accept = '확인', [string]$Cancel = '취소') {
    $dialog = New-WtConfirmDialog $Title $Message $Accept $Cancel
    [void]$dialog.Window.ShowDialog()
    [bool]$dialog.Window.Tag.Accepted
}

# 이름 한 줄을 묻는 창. [저장]은 앞뒤 공백을 뺀 이름을, [취소] · Esc는 빈 글자를 돌려준다. 비우고 저장하면 창의 오류 줄에 알린다
# -Label: 입력 칸 이름(화면 읽기용). -Note: 칸 위 설명 한 줄. -Text: 처음 글. 열리면 칸에 포커스를 두고 글을 모두 골라 둔다
function Read-WtName([string]$Title, [string]$Label, [string]$Note, [string]$Text) {
    $dialog = New-WtNameDialog $Title $Label $Note $Text
    [void]$dialog.Window.ShowDialog()
    [string]$dialog.Window.Tag.Result
}

# Read-WtName의 창을 띄우지 않고 만들기만 한다. 검사는 이 내용을 숨김 호스트에 붙여 본다
function New-WtNameDialog([string]$Title, [string]$Label, [string]$Note, [string]$Text) {
    $dialog = New-WtModal $Title
    if ($Note) { [void](Add-WtChild $dialog.Body (New-WtText $Note 'T.Sub')) }
    $box = [Windows.Controls.TextBox]::new()
    Set-WtStyle $box 'Input'
    if ($Text) { $box.Text = $Text }
    [Windows.Automation.AutomationProperties]::SetName($box, $Label)
    [void](Add-WtChild $dialog.Body $box)
    $save = New-WtButton '저장' -Kind Primary; $save.IsDefault = $true
    $cancel = New-WtButton '취소'; $cancel.IsCancel = $true
    $dialog.Window.Tag = @{ Box = $box; Error = $dialog.Error; Result = '' }
    $save.Tag = $dialog.Window
    $save.Add_Click({
            param($s, $e)
            $state = $s.Tag.Tag
            $name = $state.Box.Text.Trim()
            if (-not $name) { $state.Error.Text = '이름을 넣으세요.'; $state.Error.Visibility = 'Visible'; return }
            $state.Result = $name
            $s.Tag.DialogResult = $true
        })
    [void](Add-WtChild $dialog.Buttons $save)
    [void](Add-WtChild $dialog.Buttons $cancel)
    $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Box.Focus(); $s.Tag.Box.SelectAll() })
    $dialog.Box = $box; $dialog.Save = $save; $dialog.Cancel = $cancel
    $dialog
}

# 고친 내용을 버리게 되는 동작 앞에서 묻는 창(apps/design.md 13장): 제목 = 질문, [저장] [저장 안 함] [취소] (주 버튼이 왼쪽).
# 'save' · 'discard' · 'cancel' 중 하나를 돌려준다. Enter = 저장, Esc · 창 닫기 = 취소. -Text: 제목 아래 한 문장(무엇을 고쳤는지)
# 이 창이 떠 있는 동안 또 물으면(트레이 → 종료 · 창이 뜨기 전에 온 클릭) 겹쳐 띄우지 않고 'cancel'로 답한다
$script:saveChoiceOpen = $false
function Read-WtSaveChoice([string]$Text) {
    if ($script:saveChoiceOpen) { return 'cancel' }
    $script:saveChoiceOpen = $true
    try {
        $dialog = New-WtSaveChoiceDialog $Text
        [void]$dialog.Window.ShowDialog()
        [string]$dialog.Window.Tag.Choice
    } finally { $script:saveChoiceOpen = $false }
}

# Read-WtSaveChoice의 창을 띄우지 않고 만들기만 한다. 검사는 이 내용을 숨김 호스트에 붙여 본다
function New-WtSaveChoiceDialog([string]$Text) {
    $dialog = New-WtModal '변경 내용을 저장할까요?'
    if ($Text) { $line = New-WtText $Text; $line.TextWrapping = 'Wrap'; [void](Add-WtChild $dialog.Body $line) }
    $save = New-WtButton '저장' -Kind Primary; $save.IsDefault = $true
    $discard = New-WtButton '저장 안 함'
    $cancel = New-WtButton '취소'; $cancel.IsCancel = $true
    $dialog.Window.Tag = @{ Choice = 'cancel'; Focus = $save }
    foreach ($pair in @(@($save, 'save'), @($discard, 'discard'))) {
        $pair[0].Tag = @{ Window = $dialog.Window; Choice = $pair[1] }
        $pair[0].Add_Click({ param($s, $e) $s.Tag.Window.Tag.Choice = $s.Tag.Choice; $s.Tag.Window.DialogResult = $true })
    }
    foreach ($button in $save, $discard, $cancel) { [void](Add-WtChild $dialog.Buttons $button) }
    $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Focus.Focus() })
    $dialog.Save = $save; $dialog.Discard = $discard; $dialog.Cancel = $cancel
    $dialog
}

# 입력칸 오류 표시(디자인 7절 「입력칸」): 선과 오른쪽 오류 아이콘(EB90)을 B.Status.Error.Icon으로, 이유는 툴팁. 문구가 비면 지운다.
# 모양은 Input 스타일의 Validation.HasError 트리거가 그린다. 글이 바인딩되지 않은 칸도 쓸 수 있게 Uid에 빈 바인딩을 걸어 오류를 단다
# (근태 · 메모 찾기와 같은 방식). 글 칸이 아닌 것(고르기 칸 · 체크 상자 묶음)은 그대로 둔다. 칸 아래 문구는 부르는 탭이 쓴다
function Set-WtInputError($Box, [string]$Message) {
    if ($Box -isnot [Windows.Controls.TextBox]) { return }
    $expression = $Box.GetBindingExpression([Windows.Controls.TextBox]::TextProperty)
    if (-not $expression) { $expression = $Box.GetBindingExpression([Windows.FrameworkElement]::UidProperty) }
    if (-not $expression) {
        if (-not $Message) { return }
        $binding = [Windows.Data.Binding]::new('Value'); $binding.Source = [pscustomobject]@{ Value = '' }
        $expression = $Box.SetBinding([Windows.FrameworkElement]::UidProperty, $binding)
    }
    if ($Message) {
        [Windows.Controls.Validation]::MarkInvalid($expression,
            [Windows.Controls.ValidationError]::new([Windows.Controls.ExceptionValidationRule]::new(), $expression, $Message, $null))
    } else { [Windows.Controls.Validation]::ClearInvalid($expression) }
}

# 편집 폼 칸들의 지금 값(글 칸 · 고르기 칸 · 체크 상자 · 체크 상자 묶음)을 한 글로. 열 때 값과 비교해 고친 것이 있는지 본다
# (고친 폼을 떠날 때 Read-WtSaveChoice로 물을지). $Fields = @{ 이름 = 칸 }
function Get-WtFormState([hashtable]$Fields) {
    @(foreach ($key in @($Fields.Keys | Sort-Object)) {
            $c = $Fields[$key]
            $value = if ($c -is [Windows.Controls.TextBox]) { $c.Text }
            elseif ($c -is [Windows.Controls.ComboBox]) { [string]$c.SelectedItem }
            elseif ($c -is [Windows.Controls.Primitives.ToggleButton]) { [string]$c.IsChecked }
            elseif ($c -is [Windows.Controls.Panel]) { @($c.Children | Where-Object { $_ -is [Windows.Controls.Primitives.ToggleButton] -and $_.IsChecked } | ForEach-Object { [string]$_.Tag }) -join ',' }
            else { '' }
            "$key=$value"
        }) -join "`n"
}

# ---- 입력 칸 공통 동작 (11-24 실사용 보고: Tab 선택 · 시각 모양 · 폼 저장 키 · 틀린 칸 포커스)
# 지금 누른 보조 키. 검사는 이 함수를 바꿔 끼워 실제 키보드 없이 Ctrl 등을 준다(메모의 Get-WtMemoModifiers와 같음)
function Get-WtKeyModifiers { [Windows.Input.Keyboard]::Modifiers }

# 포커스가 Tab · Shift+Tab(키보드 이동)으로 옮겨지는 중인지. Ctrl+Tab은 탭 전환이라 뺀다. 검사가 바꿔 끼운다
function Test-WtTabNavigation {
    [Windows.Input.Keyboard]::IsKeyDown([Windows.Input.Key]::Tab) -and
        -not ((Get-WtKeyModifiers) -band [Windows.Input.ModifierKeys]::Control)
}

# 한 줄 입력 칸(Input과 그 파생 스타일)에 Tab · Shift+Tab으로 들어가면 글 전체를 고른다(Windows 대화 상자와 같음, 바로 치면 바뀐다).
# 마우스로 누를 때 · 코드가 포커스를 줄 때(창 다시 활성화 포함)는 커서를 그대로 둔다. 여러 줄 칸은 빼고, 메모 편집기의 섬은 Input 스타일이 아니라 들지 않는다.
# Input 스타일의 GotKeyboardFocus 처리기(Get-WtStyleDictionary에서 단다)가 부른다
function Select-WtInputOnTab($Box, $FocusEvent) {
    if (-not [object]::ReferenceEquals($FocusEvent.NewFocus, $Box) -or $Box.AcceptsReturn -or -not (Test-WtTabNavigation)) { return }
    $Box.SelectAll()
}

# 시각 칸: 칸을 떠날 때 0900 · 900 · 9:00 · 9를 09:00으로 바꿔 보인다(core\Records ConvertFrom-WtTimeInput). 못 읽는 글은 그대로 두고
# 틀렸다는 표시는 저장하는 쪽이 칸 아래에 쓴다(Get-WtTimeInputHint). 저장 전에도 Update-WtTimeInput으로 같은 모양으로 바꾼다
function Register-WtTimeInput($Box) {
    $Box.Add_LostKeyboardFocus({ param($s, $e) Update-WtTimeInput $s })
}
function Update-WtTimeInput($Box) {
    $text = [string]$Box.Text
    $time = ConvertFrom-WtTimeInput $text
    if ($null -ne $time -and $time -cne $text) { $Box.Text = $time }
}

# 편집 폼 저장 키(Windows 대화 상자 · Office와 같은 습관): 한 줄 입력 칸에서 Enter, 폼 어디서든 Ctrl+S.
# 여러 줄 칸의 Enter(줄 바꿈) · 펼친 고르기 칸의 Enter(고르기) · 단추의 Enter(누르기)는 그 칸이 먼저 써서 여기 오지 않는다.
# $Form = 폼 바깥 요소(키가 거쳐 올라오는 곳), $OnSave = 폼의 [저장]과 같은 일
$script:formSaveKeys = [Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()
function Register-WtFormSaveKeys($Form, [scriptblock]$OnSave) {
    $script:formSaveKeys.AddOrUpdate($Form, $OnSave)
    $Form.Add_KeyDown({ param($s, $e) Invoke-WtFormSaveKey $s $e })
}
function Invoke-WtFormSaveKey($Form, $KeyEvent) {
    $save = $null
    if ($KeyEvent.Handled -or -not $script:formSaveKeys.TryGetValue($Form, [ref]$save)) { return }
    $mods = Get-WtKeyModifiers
    $source = $KeyEvent.OriginalSource
    $enter = $KeyEvent.Key -eq [Windows.Input.Key]::Return -and $mods -eq [Windows.Input.ModifierKeys]::None -and
        $source -is [Windows.Controls.TextBox] -and -not $source.AcceptsReturn -and -not $source.IsReadOnly
    $ctrlS = $KeyEvent.Key -eq [Windows.Input.Key]::S -and $mods -eq [Windows.Input.ModifierKeys]::Control
    if (-not $enter -and -not $ctrlS) { return }
    $KeyEvent.Handled = $true
    & $save
}

# 저장했는데 칸 오류가 나면 틀린 칸으로 포커스를 옮긴다. 글 칸은 글 전체를 골라 바로 다시 치게 한다(Windows 대화 상자의 값 검사 실패와 같음).
# 칸 묶음(요일 체크 상자 줄 등)은 첫 칸으로. 표에서 칸을 눌러 편집 폼의 그 칸으로 갈 때도 쓴다. 옮겼으면 $true
function Set-WtInputFocus($Control) {
    if ($Control -is [Windows.Controls.Panel]) {
        $Control = @($Control.Children | Where-Object { $_ -is [Windows.UIElement] -and $_.Focusable -and $_.IsEnabled -and $_.IsVisible })[0]
    }
    if ($Control -isnot [Windows.UIElement] -or -not $Control.IsEnabled -or -not $Control.IsVisible) { return $false }
    [void]$Control.Focus()
    if ($Control -is [Windows.Controls.TextBox]) { $Control.SelectAll() }
    $Control.IsKeyboardFocusWithin
}

function New-WtMinuteInput([int]$Value) {
    $row = New-WtStack Horizontal 12
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input'
    $box.Width = 160; $box.Text = [string]$Value
    [Windows.Automation.AutomationProperties]::SetName($box, '새로 고침 간격 (분)')
    [void](Add-WtChild $row $box)
    $unit = New-WtText '분'; $unit.VerticalAlignment = 'Center'; [void](Add-WtChild $row $unit)
    @{ Root = $row; Box = $box }
}

function New-WtPollTimer([scriptblock]$Tick) {
    $timer = [Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromMilliseconds(250)
    $timer.Add_Tick($Tick)
    $timer
}

function Get-WtUiWorkBudget { @{ Milliseconds = 16; Items = 32 } }

# PageUp → -1, PageDown → 1, 나머지 → 0. 키 이름 글자로 비교하지 않는다:
# WPF에서 PageDown은 Next와 같은 값이라 글자로 바꾸면 'Next'가 나와 'PageDown'과 맞지 않는다(PageUp도 Prior와 같은 값)
function Get-WtPageStep($Key) {
    if ($Key -eq [Windows.Input.Key]::PageUp) { return -1 }
    if ($Key -eq [Windows.Input.Key]::PageDown) { return 1 }
    0
}

# 해 · 달 고르기. $Popup은 화면 XAML 안에 둔 Popup이다(그래야 창의 테마 자원을 물려받는다).
# OnPick { param([datetime]$Month) }는 고른 달의 1일을 받는다. 보고 있는 달은 강조색이다.
# 키: Esc 닫기, PageUp · PageDown 해 이동, Tab · 화살표로 달 칸 이동, Enter · Space 고르기
function New-WtMonthPicker($Popup, [scriptblock]$OnPick, [scriptblock]$OnToday) {
    $picker = @{ Popup = $Popup; OnPick = $OnPick; OnToday = $OnToday; Year = [datetime]::Today.Year; Current = [datetime]::Today; Buttons = [Collections.Generic.List[object]]::new(); YearText = $null }
    $panel = [Windows.Controls.Border]::new(); Set-WtStyle $panel 'Picker.Panel'; $panel.Tag = $picker
    $col = New-WtStack
    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Picker.Head'
    foreach ($step in -1, 1) {
        $tip = if ($step -lt 0) { '이전 해 (PageUp)' } else { '다음 해 (PageDown)' }
        $b = New-WtButton '' -Kind Icon -Icon $(if ($step -lt 0) { 0xE76B } else { 0xE76C }) -ToolTip $tip
        [Windows.Automation.AutomationProperties]::SetName($b, $tip)
        $b.Tag = @{ Picker = $picker; Step = $step }
        $b.Add_Click({ param($s, $e) $s.Tag.Picker.Year += $s.Tag.Step; Update-WtMonthPicker $s.Tag.Picker })
        [Windows.Controls.DockPanel]::SetDock($b, $(if ($step -lt 0) { 'Left' } else { 'Right' }))
        [void]$head.Children.Add($b)
    }
    $picker.YearText = New-WtText '' 'Picker.Year'; [void]$head.Children.Add($picker.YearText)
    $grid = [Windows.Controls.Primitives.UniformGrid]::new(); $grid.Columns = 4
    for ($m = 1; $m -le 12; $m++) {
        $b = [Windows.Controls.Button]::new(); $b.Content = "${m}월"; $b.Tag = @{ Picker = $picker; Month = $m }
        $b.Add_Click({ param($s, $e) $p = $s.Tag.Picker; $p.Popup.IsOpen = $false; & $p.OnPick ([datetime]::new($p.Year, $s.Tag.Month, 1)) })
        [void]$grid.Children.Add($b); $picker.Buttons.Add($b)
    }
    [void]$col.Children.Add($head); [void]$col.Children.Add($grid)
    # 「오늘」: 이번 달 · 오늘로 간다(OnToday를 줬을 때만)
    if ($OnToday) {
        $today = New-WtButton '오늘' -Kind Link -ToolTip '오늘로 가기'; Set-WtStyle $today 'Picker.Today'; $today.Tag = $picker
        $today.Add_Click({ param($s, $e) $p = $s.Tag; $p.Popup.IsOpen = $false; & $p.OnToday })
        [void]$col.Children.Add($today); $picker.Today = $today
    }
    $panel.Child = $col
    $panel.Add_PreviewKeyDown({ param($s, $e) if (Invoke-WtMonthPickerKey $s.Tag $e.Key) { $e.Handled = $true } })
    $Popup.Child = $panel
    $picker
}
# 고르기 창의 키: Esc 닫기, PageUp · PageDown 해 이동. 처리했으면 $true
function Invoke-WtMonthPickerKey($Picker, $Key) {
    if ($Key -eq [Windows.Input.Key]::Escape) { $Picker.Popup.IsOpen = $false; return $true }
    $step = Get-WtPageStep $Key
    if (-not $step) { return $false }
    $Picker.Year += $step; Update-WtMonthPicker $Picker
    $true
}
function Update-WtMonthPicker($Picker) {
    $Picker.YearText.Text = "$($Picker.Year)년"
    for ($i = 0; $i -lt 12; $i++) {
        $b = $Picker.Buttons[$i]
        $selected = $Picker.Year -eq $Picker.Current.Year -and ($i + 1) -eq $Picker.Current.Month
        Set-WtStyle $b $(if ($selected) { 'Picker.MonthSelected' } else { 'Picker.Month' })
        [Windows.Automation.AutomationProperties]::SetName($b, "$($Picker.Year)년 $($i + 1)월")
    }
}
# 보고 있는 달($Current)로 맞춰 연다. 그 달 칸에 포커스를 둔다
function Open-WtMonthPicker($Picker, [datetime]$Current) {
    $Picker.Current = $Current; $Picker.Year = $Current.Year
    Update-WtMonthPicker $Picker
    $Picker.Popup.IsOpen = $true
    $target = $Picker.Buttons[$Current.Month - 1]
    [void]$target.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]({ [void]$target.Focus() }.GetNewClosure()))
}

function New-WtContextMenu {
    $menu = [Windows.Controls.ContextMenu]::new()
    Set-WtResource $menu Background 'B.Card'; Set-WtResource $menu Foreground 'B.Text'
    Set-WtResource $menu FontFamily 'Font.UI'; Set-WtResource $menu FontSize 'F.Body'
    $menu
}

# 메뉴 항목 왼쪽 아이콘(디자인 7절 「메뉴」 · 9절 아이콘 표). -Danger면 위험 항목의 빨강
function New-WtMenuIcon([int]$Code, [switch]$Danger) {
    $icon = New-WtIcon $Code
    Set-WtStyle $icon $(if ($Danger) { 'Menu.Icon.Danger' } else { 'Menu.Icon' })
    $icon
}

# 메뉴 항목 하나. 누르면 & $OnClick $Value (항목마다 다른 값은 -Value로 넘긴다). -Checked면 글 앞에 ✓
# -Icon: 왼쪽 아이콘(글리프 코드). 없으면 아이콘 자리를 잡지 않는다. -Danger: 지우기처럼 되돌리기 어려운 명령(글자 · 아이콘 빨강)
# 모양은 넣는 메뉴(New-WtHomePinContextMenu)의 항목 모양을 따른다. 하위 메뉴를 여는 머리 항목에는 쓰지 않는다(하위 항목의 누름이 올라온다. New-WtSubmenuItem)
function New-WtMenuItem([string]$Text, [scriptblock]$OnClick, $Value, [switch]$Checked, [int]$Icon, [switch]$Danger) {
    $item = [Windows.Controls.MenuItem]::new()
    $item.Header = if ($Checked) { "✓ $Text" } else { $Text }
    $item.Tag = @{ OnClick = $OnClick; Value = $Value }
    if ($Danger) { Set-WtStyle $item 'Menu.Item.Danger' }
    if ($Icon) { $item.Icon = New-WtMenuIcon $Icon -Danger:$Danger }
    $item.Add_Click({ param($s, $e) & $s.Tag.OnClick $s.Tag.Value })
    $item
}

# 하위 메뉴를 여는 머리 항목(오른쪽 ›). 하위 항목은 .Items에 New-WtMenuItem으로 넣는다.
# -Fill: 펼칠 때마다 하위 항목을 만들어 돌려준다(항목이 많아 우클릭이 늦어질 때). $Value를 받는다
function New-WtSubmenuItem([string]$Text, [int]$Icon, [scriptblock]$Fill, $Value) {
    $item = [Windows.Controls.MenuItem]::new()
    $item.Header = $Text
    Set-WtStyle $item 'Home.PinSubmenuItem'
    if ($Icon) { $item.Icon = New-WtMenuIcon $Icon }
    if ($Fill) {
        $item.Tag = @{ Fill = $Fill; Value = $Value }
        [void]$item.Items.Add([Windows.Controls.MenuItem]::new())   # 항목이 하나는 있어야 펼칠 수 있다
        $item.Add_SubmenuOpened({
            param($s, $e)
            if (-not [object]::ReferenceEquals($s, $e.OriginalSource)) { return }
            $old = @($s.Items)
            foreach ($entry in @(& $s.Tag.Fill $s.Tag.Value)) { [void]$s.Items.Add($entry) }
            foreach ($entry in $old) { $s.Items.Remove($entry) }   # 새것을 먼저 넣는다(비면 하위 메뉴가 아니게 된다)
        })
    }
    $item
}

# 단추의 펼침 메뉴(단추의 ContextMenu)를 단추 아래에 둔다. -Right: 메뉴 오른쪽 끝을 단추 오른쪽 끝에 맞춘다.
# 창 오른쪽 끝 단추의 메뉴가 창 밖으로 나가지 않게 쓴다(디자인 7절 「메뉴」). 열기는 Open-WtButtonMenu, 이 함수는 자리만 정한다
function Set-WtButtonMenuPlacement($Button, [switch]$Right) {
    $menu = $Button.ContextMenu
    $menu.PlacementTarget = $Button
    $menu.HorizontalOffset = 0; $menu.VerticalOffset = 0
    if (-not $Right) { $menu.Placement = 'Bottom'; return }
    # 크기는 WPF가 넘겨 주는 단위 그대로 쓴다(배율에서 단위가 달라도 같은 단위끼리 빼므로 맞는다)
    if (-not $script:rightBelowPlacement) {
        $script:rightBelowPlacement = [Windows.Controls.Primitives.CustomPopupPlacementCallback]{
            param([Windows.Size]$PopupSize, [Windows.Size]$TargetSize, [Windows.Point]$Offset)
            , [Windows.Controls.Primitives.CustomPopupPlacement[]]@(
                [Windows.Controls.Primitives.CustomPopupPlacement]::new([Windows.Point]::new($TargetSize.Width - $PopupSize.Width, $TargetSize.Height), 'Horizontal'))
        }
    }
    $menu.CustomPopupPlacementCallback = $script:rightBelowPlacement
    $menu.Placement = 'Custom'
}
function Open-WtButtonMenu($Button, [switch]$Right) {
    Set-WtButtonMenuPlacement $Button -Right:$Right
    $Button.ContextMenu.IsOpen = $true
}

<#
키보드로 연 메뉴(Shift+F10 · 단추의 Enter · 하위 메뉴의 →)를 지킨다: 멈춰 있는 마우스 밑에 메뉴가 뜨면 WPF가 그 줄을 먼저 골라,
↓ ↓ Enter가 엉뚱한 것(삭제)을 누른다. 마우스가 실제로 움직이거나 누를 때까지 메뉴가 마우스를 보지 않게 한다. 마우스로 연 메뉴는 그대로다.
모든 메뉴의 열림을 한 곳(형식 처리기)에서 받는다. 입력 칸의 기본 메뉴도 들어가고, 메뉴를 만들고 여는 쪽은 할 일이 없다
#>
$script:menuGuard = $null   # @{ Menu; Parts(마우스를 보지 않게 한 것: 메뉴의 안쪽 · 하위 메뉴의 펼침); At(마우스 자리); Timer }
function Register-WtMenuGuard {
    # 형식 처리기는 프로세스에 한 번만 달 수 있다. 모듈을 다시 불러오면 할 일만 새 모듈 것으로 바꾼다
    $added = [AppDomain]::CurrentDomain.GetData('WtMenuGuard')
    [AppDomain]::CurrentDomain.SetData('WtMenuGuard', { param($What, $Source, $EventInfo) Invoke-WtMenuGuard $What $Source $EventInfo })
    if ($added) { return }
    $menuType = [Windows.Controls.ContextMenu]
    [Windows.EventManager]::RegisterClassHandler($menuType, $menuType::OpenedEvent, [Windows.RoutedEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtMenuGuard')) 'open' $s $e })
    [Windows.EventManager]::RegisterClassHandler($menuType, $menuType::ClosedEvent, [Windows.RoutedEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtMenuGuard')) 'close' $s $e })
    [Windows.EventManager]::RegisterClassHandler($menuType, [Windows.Input.Mouse]::PreviewMouseDownOutsideCapturedElementEvent, [Windows.Input.MouseButtonEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtMenuGuard')) 'press' $s $e })
    [Windows.EventManager]::RegisterClassHandler([Windows.Controls.MenuItem], [Windows.Controls.MenuItem]::SubmenuOpenedEvent, [Windows.RoutedEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtMenuGuard')) 'sub' $s $e })
}
function Invoke-WtMenuGuard([string]$What, $Source, $EventInfo) {
    $byKeyboard = [Windows.Input.InputManager]::Current.MostRecentInputDevice -is [Windows.Input.KeyboardDevice]
    switch ($What) {
        'open' {
            # 메뉴 안쪽만 막는다. 메뉴 자신은 마우스를 잡고 있어, 막으면 WPF가 잡기를 놓고 메뉴를 바로 닫는다
            Stop-WtMenuGuard
            if (-not $byKeyboard) { return }
            [void]$Source.ApplyTemplate()
            if ([Windows.Media.VisualTreeHelper]::GetChildrenCount($Source)) { Add-WtMenuGuard $Source ([Windows.Media.VisualTreeHelper]::GetChild($Source, 0)) }
        }
        'close' { if ($script:menuGuard -and [object]::ReferenceEquals($script:menuGuard.Menu, $Source)) { Stop-WtMenuGuard } }
        'sub' {
            if (-not $byKeyboard -or -not [object]::ReferenceEquals($Source, $EventInfo.OriginalSource)) { return }
            $owner = $Source
            while ($owner -and $owner -isnot [Windows.Controls.ContextMenu]) { $owner = [Windows.LogicalTreeHelper]::GetParent($owner) }
            $popup = $Source.Template.FindName('PART_Popup', $Source)   # 펼침은 다른 창이라 메뉴를 막아도 막히지 않는다
            if ($owner -and $popup -and $popup.Child) { Add-WtMenuGuard $owner $popup.Child }
        }
        'press' {
            # 움직이지 않고 눌렀다. 안쪽을 막은 동안은 메뉴 위의 누름도 WPF가 밖을 누른 것으로 본다. 메뉴 위면 풀고(닫히지 않게) 떼는 것으로 항목이 눌린다
            if (-not $script:menuGuard) { return }
            $over = @($script:menuGuard.Parts | Where-Object { Test-WtPointerOver $_ }).Count -gt 0
            Stop-WtMenuGuard
            if ($over) { $EventInfo.Handled = $true }
        }
    }
}
function Add-WtMenuGuard($Menu, $Part) {
    if (-not $script:menuGuard) {
        $timer = [Windows.Threading.DispatcherTimer]::new()
        $timer.Interval = [TimeSpan]::FromMilliseconds(40)
        $timer.Add_Tick({ Step-WtMenuGuard })
        $script:menuGuard = @{ Menu = $Menu; Parts = [Collections.Generic.List[object]]::new(); At = (Get-WtPointerPosition); Timer = $timer }
        $timer.Start()
    }
    $Part.IsHitTestVisible = $false
    $script:menuGuard.Parts.Add($Part)
}
function Step-WtMenuGuard { if ($script:menuGuard -and (Get-WtPointerPosition) -ne $script:menuGuard.At) { Stop-WtMenuGuard } }
function Stop-WtMenuGuard {
    $guard = $script:menuGuard
    if (-not $guard) { return }
    $script:menuGuard = $null
    $guard.Timer.Stop()
    foreach ($part in $guard.Parts) { $part.ClearValue([Windows.UIElement]::IsHitTestVisibleProperty) }
}
# 화면에서의 마우스 자리(요소 기준이면 스크롤 · 펼침 애니메이션에도 바뀐다) · 요소가 마우스 아래인지. 검사는 이 둘을 바꿔 끼운다
function Get-WtPointerPosition { [Windows.Forms.Control]::MousePosition }
function Test-WtPointerOver($Element) {
    $at = [Windows.Input.Mouse]::GetPosition($Element)
    $at.X -ge 0 -and $at.Y -ge 0 -and $at.X -lt $Element.ActualWidth -and $at.Y -lt $Element.ActualHeight
}

<#
입력 칸(TextBox)의 우클릭 메뉴. 메뉴를 따로 달지 않은 칸은 WPF의 회색 기본 메뉴가 뜨므로, 처음 열 때 그 칸의 메뉴를 만들어 단다.
칸마다 제 메뉴를 가져 여러 창 · 대화상자에서 주인이 겹치지 않는다. 메뉴를 단 칸(메모 편집기 · 작업계획서)과 일부러 뺀 칸($null)은 그대로 둔다.
형식 처리기라 TextBox의 기본 메뉴 처리(TextBoxBase)보다 먼저 온다. 그 뒤에 WPF가 누른 자리로 커서를 옮기므로(고른 글이 풀릴 수 있음)
쓸 수 있는 항목은 메뉴가 열린 때 다시 정한다. 켜고 끄는 것은 편집 명령이 한다(읽기 전용이면 잘라내기 · 붙여넣기가 꺼짐)
#>
function Register-WtInputMenu {
    $added = [AppDomain]::CurrentDomain.GetData('WtInputMenu')   # 프로세스에 한 번(Register-WtMenuGuard와 같은 방식)
    [AppDomain]::CurrentDomain.SetData('WtInputMenu', { param($Box) Initialize-WtInputMenu $Box })
    if ($added) { return }
    [Windows.EventManager]::RegisterClassHandler([Windows.Controls.TextBox], [Windows.FrameworkElement]::ContextMenuOpeningEvent,
        [Windows.Controls.ContextMenuEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtInputMenu')) $s })
}
function Initialize-WtInputMenu($Box) {
    if ($null -eq $Box.ContextMenu -and $Box.ReadLocalValue([Windows.FrameworkElement]::ContextMenuProperty) -eq [Windows.DependencyProperty]::UnsetValue) {
        $Box.ContextMenu = New-WtInputMenu $Box
    }
}
function New-WtInputMenu($Box) {
    $menu = New-WtHomePinContextMenu
    foreach ($spec in @(@('Cut', '잘라내기', 'Ctrl+X', 0xE8C6), @('Copy', '복사', 'Ctrl+C', 0xE8C8), @('Paste', '붙여넣기', 'Ctrl+V', 0xE77F), $null, @('SelectAll', '모두 선택', 'Ctrl+A', 0xE8B3))) {
        if (-not $spec) { [void]$menu.Items.Add([Windows.Controls.Separator]::new()); continue }
        $item = [Windows.Controls.MenuItem]::new()
        $item.Header = $spec[1]; $item.InputGestureText = $spec[2]; $item.Icon = New-WtMenuIcon $spec[3]; $item.Tag = $spec[0]; $item.CommandTarget = $Box
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true)
        [void]$menu.Items.Add($item)
    }
    $menu.Add_Opened({ param($s, $e) Update-WtInputMenu $s })
    $menu
}
function Update-WtInputMenu($Menu) {
    $Box = $Menu.Items[0].CommandTarget
    # 꺼진 항목의 이유(메모 본문 메뉴와 같은 말)
    $fixed = if ($Box.IsReadOnly) { '읽기만 할 수 있습니다' } else { '' }
    $noText = if ($Box.SelectionLength) { '' } else { '글을 먼저 선택하세요' }
    $paste = $false; try { $paste = [Windows.Clipboard]::ContainsText() } catch { }
    $reasons = @{ Cut = $(if ($fixed) { $fixed } else { $noText }); Copy = $noText; Paste = $(if ($fixed) { $fixed } elseif (-not $paste) { '붙여넣을 글이 없습니다' } else { '' }) }
    foreach ($item in $Menu.Items) {
        if ($item -isnot [Windows.Controls.MenuItem]) { continue }
        # 명령을 다시 달면 바로 그 칸의 지금 상태로 켜지고 꺼진다
        $item.Command = $null; $item.Command = [Windows.Input.ApplicationCommands]::([string]$item.Tag)
        $item.ToolTip = if ($reasons[$item.Tag]) { $reasons[$item.Tag] } else { $null }
    }
}

# 메뉴 안의 묶음 이름(누를 수 없는 줄)
function New-WtMenuCaption([string]$Text) {
    $item = [Windows.Controls.MenuItem]::new()
    $item.Header = $Text; $item.IsEnabled = $false
    $item
}

function Get-WtVisualChild($Root, [type]$Type) {
    if ($Root -is $Type) { return $Root }
    for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($Root); $i++) {
        $found = Get-WtVisualChild ([Windows.Media.VisualTreeHelper]::GetChild($Root, $i)) $Type
        if ($found) { return $found }
    }
    $null
}

Export-ModuleMember -Function New-WtMonthPicker, Update-WtMonthPicker, Open-WtMonthPicker, Invoke-WtMonthPickerKey, Get-WtPageStep
Export-ModuleMember -Function Get-WtUiWorkBudget, New-WtPollTimer, New-WtTaskGrid, New-WtTaskPage, New-WtModal, Show-WtModal, New-WtConfirmDialog, Show-WtConfirm, Read-WtName, Read-WtSaveChoice, Set-WtInputError, Get-WtFormState, New-WtMinuteInput, New-WtContextMenu, New-WtMenuItem, New-WtMenuIcon, New-WtSubmenuItem, New-WtMenuCaption,
    Get-WtKeyModifiers, Register-WtTimeInput, Update-WtTimeInput, Register-WtFormSaveKeys, Set-WtInputFocus,
    Set-WtButtonMenuPlacement, Open-WtButtonMenu, Get-WtVisualChild,
    Get-WtStyleDictionary, Add-WtViewStyles, ConvertFrom-WtXaml, Get-WtNamedElements, Set-WtStyle, Set-WtResource,
    New-WtText, New-WtIcon, New-WtStack, Add-WtChild, New-WtCard, New-WtCardHeader, New-WtButton, New-WtButtonContent, New-WtSegmented, New-WtSearchBox, New-WtTag, New-WtFilterChip,
    New-WtPageHeader, New-WtPage, Enable-WtParentMouseWheel, New-WtEmptyState, Format-WtDate, Show-WtMessage, Confirm-WtYesNo, Show-WtError

# 상태에 따른 치수·배치만 바꾼다. 저장·단축키 판단은 Shell이 한다.
function Set-WtNavBadge($Item, [bool]$Visible) {
    $Item.IconDot.Visibility = if ($Visible) { 'Visible' } else { 'Collapsed' }
    Set-WtResource $Item.IconDot Fill $(if ($Item.Addon.BadgeKind -eq 'active') { 'B.Accent' } else { 'B.Status.Warning.Icon' })
}

function New-WtNavSeparator {
    $line = [Windows.Controls.Border]::new()
    Set-WtStyle $line 'Shell.NavSeparator'
    $line
}

function New-WtStatusButton([string]$Text, [int]$Icon = 0) {
    $button = [Windows.Controls.Button]::new()
    Set-WtStyle $button 'Btn.Status'
    $button.Content = (Get-WtStyleDictionary Base)['Shell.StatusItem'].LoadContent()
    Set-WtStatusContent $button $Text $Icon
    $button
}

function Set-WtStatusContent($Button,[string]$Text,[int]$Icon) {
    $row=$Button.Content
    $row.FindName('Text').Text = $Text
    $row.FindName('Icon').Text = if ($Icon) { [string][char]$Icon } else { '' }
    $row.FindName('Icon').Visibility = if ($Icon) { 'Visible' } else { 'Collapsed' }
}

# 오른쪽은 원래 폭을 유지한다. 왼쪽은 뒤에서부터 폭을 확보해 앞 항목부터 줄인다.
function Set-WtStatusLayout($Panel) {
    $remaining = $Panel.ActualWidth
    for ($i = $Panel.Children.Count - 1; $i -ge 0; $i--) {
        $button = $Panel.Children[$i]
        $button.MaxWidth = [double]::PositiveInfinity
        $button.Measure([Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity))
        $naturalWidth = $button.DesiredSize.Width
        $width = [math]::Min($remaining, $naturalWidth)
        # 남는 폭이 충분하면 원래 측정·배치에 맡긴다. 자연 폭으로 다시 제한하면 배치 반올림으로 끝 글자가 잘린다.
        if ($naturalWidth -gt $remaining) { $button.MaxWidth = [math]::Max(0, $width) }
        $remaining = [math]::Max(0, $remaining - $width)
    }
}
function Set-WtSidePanelLayout($Panel, [bool]$Collapsed, [bool]$Narrow) {
    $railWidth = (Get-WtStyleDictionary Base)['F.SidePanel.RailWidth']
    $Panel.Root.Width = if ($Collapsed -or $Narrow) { $railWidth } else { $Panel.Width }
    $Panel.Root.HorizontalAlignment = $Panel.Side
    $Panel.Expanded.Width = $Panel.Width
    $Panel.Expanded.HorizontalAlignment = $Panel.Side
    $Panel.Rail.HorizontalAlignment = $Panel.Side
    $Panel.Expanded.Visibility = if ($Collapsed) { 'Collapsed' } else { 'Visible' }
    $Panel.Rail.Visibility = if ($Collapsed) { 'Visible' } else { 'Collapsed' }
    # 카드 사이는 간격으로 나눈다. 내용 위에 겹칠 때만 선으로 경계를 보인다.
    $gap = (Get-WtStyleDictionary Base)['F.SidePanel.Gap']
    $Panel.Root.Margin = if ($Panel.Side -eq 'Right') { [Windows.Thickness]::new($gap, 0, 0, 0) } else { [Windows.Thickness]::new(0, 0, $gap, 0) }
    $Panel.Expanded.BorderThickness = [Windows.Thickness]::new($(if ($Narrow -and -not $Collapsed) { 1 } else { 0 }))
    # 겹칠 때 카드는 레일 자리보다 넓다. 넘치는 만큼 왼쪽 여백을 빼지 않으면 WPF가 레일 폭으로 잘라 그린다
    $Panel.Expanded.Margin = [Windows.Thickness]::new($(if ($Narrow -and -not $Collapsed) { $railWidth - $Panel.Width } else { 0 }), 0, 0, 0)
    [Windows.Controls.DockPanel]::SetDock($Panel.Collapse, $(if ($Panel.Side -eq 'Right') { 'Left' } else { 'Right' }))
    $Panel.CollapseGlyph.Text = [string][char]$(if ($Panel.Side -eq 'Right') { 0xE76C } else { 0xE76B })
    $Panel.OpenGlyph.Text = [string][char]$(if ($Panel.Side -eq 'Right') { 0xE76B } else { 0xE76C })
}

Export-ModuleMember -Function Get-WtShellXaml, Set-WtNavBadge, New-WtNavSeparator, New-WtStatusButton, Set-WtStatusContent, Set-WtStatusLayout, Set-WtSidePanelLayout

# 메뉴 툴팁은 항목 오른쪽에 두고, 내용 높이가 달라져도 항목과 세로 가운데를 맞춘다.
function Set-WtNavToolTip($Button, [string]$Text) {
    [Windows.Controls.ToolTipService]::SetPlacement($Button, [Windows.Controls.Primitives.PlacementMode]::Right)
    if ($Button.ToolTip -isnot [Windows.Controls.ToolTip]) {
        $tip = [Windows.Controls.ToolTip]::new()
        Set-WtStyle $tip 'ToolTip'
        $tip.Placement = 'Right'
        $tip.PlacementTarget = $Button
        $tip.Add_Opened({ param($s, $e) Update-WtNavToolTipPlacement $s })
        $tip.Add_SizeChanged({ param($s, $e) Update-WtNavToolTipPlacement $s })
        $Button.ToolTip = $tip
    }
    $Button.ToolTip.Content = $Text
}
function Update-WtNavToolTipPlacement($Tip) {
    $button = $Tip.PlacementTarget
    if (-not $button) { return }
    $Tip.VerticalOffset = ($button.ActualHeight - $Tip.ActualHeight) / 2
    if ($button.Parent) { $Tip.HorizontalOffset = $button.Parent.Margin.Right }
}
Export-ModuleMember -Function Set-WtNavToolTip, New-WtPartRow, New-WtPartListHead

function New-WtUtilityPageHeader([string]$Title) {
    $header = New-WtPageHeader $Title
    $header.ClearValue([Windows.FrameworkElement]::MarginProperty)
    Set-WtStyle $header 'Utility.PageHeader'
    $header
}
Export-ModuleMember -Function New-WtUtilityPageHeader

# 홈 전용 배치 · 공통 부품. 값은 디자인 3판 7·8절.
# 카드는 모두 내용 높이다. 내용이 창보다 작으면 카드 아래로 창 바탕이 보이고, 크면 화면 전체가 스크롤된다.
function New-WtHomeLayout {
    $scroll = [Windows.Controls.ScrollViewer]::new()
    $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'; $scroll.Focusable = $false
    $root = [Windows.Controls.DockPanel]::new()
    $viewport = [Windows.Data.Binding]::new('ViewportHeight'); $viewport.Source = $scroll
    [void]$root.SetBinding([Windows.FrameworkElement]::MinHeightProperty, $viewport)
    $headArea = New-WtStack Vertical; Set-WtStyle $headArea 'Home.Head'
    $title = New-WtText '' 'T.Display'; [void]$headArea.Children.Add($title)
    $head = New-WtStack Vertical; [void]$headArea.Children.Add($head)
    [Windows.Controls.DockPanel]::SetDock($headArea, 'Top'); [void]$root.Children.Add($headArea)
    $grid = [Windows.Controls.Grid]::new()
    foreach ($width in @([Windows.GridLength]::new(1, 'Star'), [Windows.GridLength]::new(8), [Windows.GridLength]::new(320))) {
        $column = [Windows.Controls.ColumnDefinition]::new(); $column.Width = $width; $grid.ColumnDefinitions.Add($column)
    }
    $main = [Windows.Controls.DockPanel]::new(); $main.Tag = [double]8; $main.LastChildFill = $false
    $side = [Windows.Controls.DockPanel]::new(); $side.Tag = [double]8; $side.LastChildFill = $false
    [Windows.Controls.Grid]::SetColumn($side, 2)
    [void]$grid.Children.Add($main); [void]$grid.Children.Add($side); [void]$root.Children.Add($grid)
    $scroll.Content = $root
    @{ Root = $scroll; Title = $title; Head = $head; Main = $main; Side = $side }
}

function New-WtHomePinMenuItem($Shortcut, [scriptblock]$OnChange, [bool]$Pinned = (Test-WtHomePin -Page $Shortcut.Page -Key $Shortcut.Key)) {
    $menuItem = [Windows.Controls.MenuItem]::new()
    $menuItem.Header = if ($Pinned) { '홈 고정 해제' } else { '홈에 고정' }
    $menuItem.Tag = @{ Shortcut = $Shortcut; OnChange = $OnChange }
    $menuItem.Add_Click({
            param($s, $e)
            $target = $s.Tag.Shortcut
            Set-WtHomePin -Page $target.Page -Key $target.Key -Title $target.Title -Sub $target.Sub -Icon $target.Icon -Pinned:(-not (Test-WtHomePin -Page $target.Page -Key $target.Key))
            if ($s.Tag.OnChange) { & $s.Tag.OnChange }
        })
    $menuItem
}

function New-WtShortcutTile($Shortcut, [scriptblock]$OnChange) {
    $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Home.Tile'
    $button.Tag = $Shortcut; $button.ToolTip = $Shortcut.Title
    [Windows.Automation.AutomationProperties]::SetName($button, $Shortcut.Title)
    $row = [Windows.Controls.DockPanel]::new()
    $icon = New-WtIcon ([int]$Shortcut.Icon); $icon.Width = 16; $icon.Height = 16; $icon.Margin = [Windows.Thickness]::new(0, 0, 12, 0)
    Set-WtResource $icon Foreground 'B.Text.Secondary'
    [Windows.Controls.DockPanel]::SetDock($icon, 'Left'); [void]$row.Children.Add($icon)
    $texts = New-WtStack Vertical; $texts.VerticalAlignment = 'Center'
    $titleText = New-WtText $Shortcut.Title; $titleText.TextWrapping = 'NoWrap'; $titleText.TextTrimming = 'CharacterEllipsis'
    $subText = New-WtText $Shortcut.Sub 'T.CaptionMuted'; $subText.TextWrapping = 'NoWrap'; $subText.TextTrimming = 'CharacterEllipsis'
    [void]$texts.Children.Add($titleText); [void]$texts.Children.Add($subText); [void]$row.Children.Add($texts)
    $button.Content = $row
    $button.Add_Click({ param($s, $e) Open-WtPage -Id $s.Tag.Page -Args @{ Key = $s.Tag.Key } })
    $button.ContextMenu = New-WtHomePinContextMenu
    $button.ContextMenu.Tag = $OnChange
    [void]$button.ContextMenu.Items.Add((New-WtHomePinMenuItem $Shortcut -OnChange $OnChange -Pinned $Shortcut.Pinned))
    $button.Add_ContextMenuOpening({
            param($s, $e)
            $s.ContextMenu.Items.Clear()
            [void]$s.ContextMenu.Items.Add((New-WtHomePinMenuItem $s.Tag -OnChange $s.ContextMenu.Tag))
        })
    $button
}

function New-WtShortcutCard([object[]]$Items, [scriptblock]$OnChange, $Reuse) {
    $card = $Reuse ?? (New-WtCard)
    if ($null -ne $card.Tag -and $card.Tag.Count -eq $Items.Count -and
        (!$Items.Count -or !(Compare-Object $card.Tag $Items -Property Page,Key,Title,Sub,Icon,Pinned,Count -SyncWindow 0 -CaseSensitive))) { return $card }
    $card.Tag = $Items
    Set-WtStyle $card 'Home.Card'
    $panel = New-WtStack Vertical 4
    [void](Add-WtChild $panel (New-WtText '바로 가기' 'T.H2'))
    $card.Child = $panel
    if (-not $Items.Count) { [void](Add-WtChild $panel (New-WtText '자주 연 항목이 여기에 표시됩니다' 'T.Sub')); return $card }
    $grid = [Windows.Controls.Grid]::new()
    foreach ($width in @([Windows.GridLength]::new(1, 'Star'), [Windows.GridLength]::new(32), [Windows.GridLength]::new(1, 'Star'))) {
        $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = $width; $grid.ColumnDefinitions.Add($cd)
    }
    for ($i = 0; $i -lt [Math]::Min(8, $Items.Count); $i++) {
        $rowIndex = [int][Math]::Floor($i / 2)
        if ($i % 2 -eq 0) { $rd = [Windows.Controls.RowDefinition]::new(); $rd.Height = [Windows.GridLength]::Auto; $grid.RowDefinitions.Add($rd) }
        $tile = New-WtShortcutTile $Items[$i] -OnChange $OnChange
        [Windows.Controls.Grid]::SetColumn($tile, ($i % 2) * 2); [Windows.Controls.Grid]::SetRow($tile, $rowIndex)
        [void]$grid.Children.Add($tile)
    }
    [void](Add-WtChild $panel $grid)
    $card
}

# 콜백은 달 이동만 맡는다. 날짜 이동은 코어의 CalendarHost 등록을 거친다.
function New-WtMiniCalendar([datetime]$Month, $Calendar, [scriptblock]$OnMonth, $Reuse) {
    $card=$Reuse ?? (New-WtCalendarCard)
    $card.ClearValue([Windows.FrameworkElement]::MarginProperty)
    $state=$card.Tag
    $state.Month=$Month; $state.OnMonth=$OnMonth
    $state.Title.Text=Format-WtDate $Month 'yyyy년 M월'
    $first = [datetime]::new($Month.Year, $Month.Month, 1); $start = $first.AddDays(-[int]$first.DayOfWeek)
    $hostAddon = Get-WtCalendarHost
    for ($i = 0; $i -lt 42; $i++) {
        $date = $start.AddDays($i)
        $dayBucket = if ($Calendar.Days -and $i -lt $Calendar.Days.Count -and $Calendar.Days[$i].Date -eq $date) { $Calendar.Days[$i].Items } else { $Calendar.Items }
        $mark = Get-WtCalendarMark $date $dayBucket
        $isToday = $date -eq [datetime]::Today; $inMonth = $date.Month -eq $Month.Month
        $weekend = $date.DayOfWeek -in [DayOfWeek]::Sunday, [DayOfWeek]::Saturday
        $button=$state.Days.Children[$i]
        $button.Tag=@{ Page=$hostAddon.Id; Date=$date }
        [Windows.Automation.AutomationProperties]::SetName($button, (ConvertTo-WtDateText $date))
        $button.IsEnabled = $null -ne $hostAddon
        $button.ToolTip = if ($Calendar.Errors.Count) { @($Calendar.Errors.Reason) -join "`n" } elseif ($mark.ToolTip) { $mark.ToolTip } else { Format-WtDate $date -Kind text }
        $circle=$button.Content; $number=$circle.Child; $number.Text=[string]$date.Day
        $painted = $inMonth -and $mark.Kind
        Set-WtResource $number Foreground $(if ($isToday) { 'B.OnAccent' } elseif (-not $inMonth) { 'B.Text.Disabled' } elseif ($painted) { $mark.Fore } elseif ($weekend) { 'B.Text.Tertiary' } else { 'B.Text.Primary' })
        if ($isToday) { $number.FontWeight='SemiBold' } else { $number.ClearValue([Windows.Controls.TextBlock]::FontWeightProperty) }
        if ($isToday -or $painted) { Set-WtResource $circle Background $(if ($isToday) { 'B.Accent' } else { $mark.Back }) }
        else { $circle.ClearValue([Windows.Controls.Border]::BackgroundProperty) }
    }
    $card
}

function New-WtCalendarCard {
    $card = New-WtCard; Set-WtStyle $card 'Home.Card'
    $card.Tag = @{}
    $col = New-WtStack Vertical
    $header = [Windows.Controls.Grid]::new(); $header.Height = 28; $header.Margin = [Windows.Thickness]::new(0, 0, 0, 4)
    $monthText = $card.Tag.Title = New-WtText '' 'T.H2'; $monthText.VerticalAlignment = 'Center'
    [void]$header.Children.Add($monthText)
    $nav = New-WtStack Horizontal 4; $nav.HorizontalAlignment = 'Right'
    foreach ($step in -1, 1) {
        $button = New-WtButton '' -Kind Icon -Icon $(if ($step -lt 0) { 0xE76B } else { 0xE76C }) -ToolTip $(if ($step -lt 0) { '이전 달' } else { '다음 달' })
        [Windows.Automation.AutomationProperties]::SetName($button, [string]$button.ToolTip)
        $button.Tag = @{ Step = $step; State = $card.Tag }
        $button.Add_Click({ param($s, $e) & $s.Tag.State.OnMonth ($s.Tag.State.Month.AddMonths($s.Tag.Step)) })
        [void](Add-WtChild $nav $button)
    }
    [void]$header.Children.Add($nav); [void](Add-WtChild $col $header)
    $week = [Windows.Controls.Primitives.UniformGrid]::new(); $week.Columns = 7; $week.Height = 20
    foreach ($name in '일', '월', '화', '수', '목', '금', '토') {
        $text = New-WtText $name 'T.CaptionMuted'; $text.TextAlignment = 'Center'; [void]$week.Children.Add($text)
    }
    [void](Add-WtChild $col $week)
    $days = $card.Tag.Days = [Windows.Controls.Primitives.UniformGrid]::new(); $days.Columns = 7; $days.Rows = 6
    $template=(Get-WtStyleDictionary Base)['Home.DayCell']
    for ($i = 0; $i -lt 42; $i++) {
        $button=$template.LoadContent()
        $button.Add_Click({ param($s,$e) if ($s.Tag.Page) { Open-WtPage -Id $s.Tag.Page -Args @{Date=$s.Tag.Date} } })
        [void]$days.Children.Add($button)
    }
    [void](Add-WtChild $col $days)
    $legend = New-WtStack Horizontal 16; $legend.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
    foreach ($entry in @(@('업무외', 'B.Cal.Overtime.Bg'), @('휴가', 'B.Cal.Leave.Bg'), @('휴무일', 'B.Status.Error.Bg'))) {
        $item = New-WtStack Horizontal 6
        $swatch = [Windows.Controls.Border]::new(); $swatch.Width = 12; $swatch.Height = 12; $swatch.CornerRadius = 6
        Set-WtResource $swatch Background $entry[1]
        [void](Add-WtChild $item $swatch); [void](Add-WtChild $item (New-WtText $entry[0] 'T.Sub'))
        [void](Add-WtChild $legend $item)
    }
    [void](Add-WtChild $col $legend); $card.Child = $col; $card
}

# 시간 막대. 폭은 카드에 맞추므로 일정은 분으로 들고, 자리는 Set-WtTimelineLayout이 계산한다.
function New-WtTimeline([object[]]$Items, [datetime]$Date, [string]$Page, [string]$ErrorText = '') {
    $card = New-WtCard; Set-WtStyle $card 'Home.Card'
    $col = New-WtStack Vertical
    $header = New-WtCardHeader '오늘 일정' ([string]$Items.Count) '일정 열기' $Page
    $header.Margin = [Windows.Thickness]::new(0)
    [void](Add-WtChild $col $header)
    $allDay = @($Items | Where-Object AllDay)
    if ($allDay.Count) {
        $row = New-WtStack Horizontal 8
        $label = New-WtText '하루 종일' 'T.Sub'; $label.VerticalAlignment = 'Center'; [void](Add-WtChild $row $label)
        foreach ($entry in $allDay) {
            $button = New-WtButton $entry.Title -Kind Link
            $button.MinHeight = 20; $button.Tag = @{ Page = $Page; Date = $Date; Id = $entry.Id }; $button.ToolTip = $entry.ToolTip
            $button.Add_Click({ param($s, $e) Open-WtPage -Id $s.Tag.Page -Args @{ Date = $s.Tag.Date; Id = $s.Tag.Id } })
            [void](Add-WtChild $row $button)
        }
        [void](Add-WtChild $col $row)
    }
    $canvas = [Windows.Controls.Canvas]::new(); $canvas.Height = 116; $canvas.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
    # 그날 적용되는 업무시간 규칙(설계 15.1)
    $workHours = Get-WtWorkHours -Date $Date
    $workStart = (ConvertFrom-WtTimeText $workHours['work.start']).TotalMinutes
    $workEnd = (ConvertFrom-WtTimeText $workHours['work.end']).TotalMinutes
    $rangeStart = $workStart - 60; $rangeEnd = $workEnd + 120
    $rail = [Windows.Controls.Border]::new(); $rail.Height = 20; $rail.CornerRadius = 2
    Set-WtResource $rail Background 'B.Bg.Subtle'
    [Windows.Controls.Canvas]::SetTop($rail, 44); [void]$canvas.Children.Add($rail)
    $work = [Windows.Controls.Border]::new(); $work.Height = 20
    Set-WtResource $work Background 'B.Cal.Work'
    [Windows.Controls.Canvas]::SetTop($work, 44); [void]$canvas.Children.Add($work)
    $ticks = [Collections.Generic.List[object]]::new()
    $minutes = @($rangeStart) + @(for ($minute = [Math]::Ceiling(($rangeStart + 1) / 120) * 120; $minute -lt $rangeEnd; $minute += 120) { $minute }) + @($rangeEnd)
    foreach ($minute in $minutes) {
        $text = New-WtText ($Date.AddMinutes($minute).ToString('HH', [Globalization.CultureInfo]::InvariantCulture)) 'T.CaptionMuted'
        $text.Width = 24; $text.TextAlignment = if ($minute -eq $rangeStart) { 'Left' } elseif ($minute -eq $rangeEnd) { 'Right' } else { 'Center' }
        [Windows.Controls.Canvas]::SetTop($text, 24); [void]$canvas.Children.Add($text)
        $ticks.Add(@{ Text = $text; Minute = $minute })
    }
    $events = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($Items | Where-Object { -not $_.AllDay } | Sort-Object Start, End, Title)) {
        $a = ($entry.Start - $Date.Date).TotalMinutes; $b = if ($entry.End -gt $entry.Start) { ($entry.End - $Date.Date).TotalMinutes } else { $a }
        $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Home.TimelineEvent'
        $button.Tag = @{ Page = $Page; Date = $Date; Id = $entry.Id }; $button.ToolTip = $entry.ToolTip
        [Windows.Automation.AutomationProperties]::SetName($button, $entry.Title)
        $button.Add_Click({ param($s, $e) Open-WtPage -Id $s.Tag.Page -Args @{ Date = $s.Tag.Date; Id = $s.Tag.Id } })
        if ($a -lt $rangeStart -or $b -gt $rangeEnd) {
            $markers = [Windows.Controls.Grid]::new(); $markers.Width = 10
            foreach ($side in 'Left', 'Right') {
                if (($side -eq 'Left' -and $a -ge $rangeStart) -or ($side -eq 'Right' -and $b -le $rangeEnd)) { continue }
                $marker = New-WtIcon $(if ($side -eq 'Left') { 0xE76B } else { 0xE76C }); $marker.FontSize = 12
                Set-WtResource $marker Foreground 'B.OnAccent'; $marker.HorizontalAlignment = $side
                [void]$markers.Children.Add($marker)
            }
            $button.Content = $markers
        }
        [void]$canvas.Children.Add($button)
        $caption = New-WtText ($entry.Start.ToString('HH:mm', [Globalization.CultureInfo]::InvariantCulture) + ' ' + $entry.Title) 'T.Sub'
        $caption.TextWrapping = 'NoWrap'; $caption.TextTrimming = 'CharacterEllipsis'; $caption.IsHitTestVisible = $false; [void]$canvas.Children.Add($caption)
        $alarm = $null
        if ($entry.Alarm) {
            $alarm = New-WtIcon 0xEA8F; $alarm.FontSize = 12; Set-WtResource $alarm Foreground 'B.Accent'; $alarm.ToolTip = $entry.ToolTip
            [void]$canvas.Children.Add($alarm)
        }
        $events.Add(@{ Entry = $entry; Start = $a; End = $b; Button = $button; Caption = $caption; Alarm = $alarm })
    }
    $more = New-WtText '' 'T.Sub'; $more.Visibility = 'Collapsed'
    [Windows.Controls.Canvas]::SetRight($more, 0); [Windows.Controls.Canvas]::SetTop($more, 70); [void]$canvas.Children.Add($more)
    $nowLine = [Windows.Controls.Border]::new(); $nowLine.Width = 2; $nowLine.Height = 28; $nowLine.IsHitTestVisible = $false
    Set-WtResource $nowLine Background 'B.Text.Primary'; [Windows.Controls.Canvas]::SetTop($nowLine, 40); [void]$canvas.Children.Add($nowLine)
    $nowLabel = New-WtText '' 'T.Sub'; Set-WtResource $nowLabel Foreground 'B.Text.Primary'; $nowLabel.Width = 96; $nowLabel.TextAlignment = 'Center'; $nowLabel.IsHitTestVisible = $false
    [Windows.Controls.Canvas]::SetTop($nowLabel, 0); [void]$canvas.Children.Add($nowLabel)
    $canvas.Tag = @{ Date = $Date; Start = $rangeStart; End = $rangeEnd; WorkStart = $workStart; WorkEnd = $workEnd; Now = (Get-Date)
        Rail = $rail; Work = $work; Ticks = $ticks; Events = $events; More = $more; Line = $nowLine; Label = $nowLabel }
    $canvas.Add_SizeChanged({ param($s, $e) Set-WtTimelineLayout $s })
    Update-WtTimelineNow $canvas
    [void](Add-WtChild $col $canvas)
    if ($ErrorText) { $message = New-WtText '일정 파일을 읽지 못했습니다' 'T.Sub'; $message.ToolTip = $ErrorText; [void](Add-WtChild $col $message) }
    elseif (-not $Items.Count) { [void](Add-WtChild $col (New-WtText '오늘 일정 없음' 'T.Sub')) }
    $card.Child = $col
    @{ Card = $card; Timeline = $canvas }
}

# 시간 막대 글 · 아이콘의 폭. 접힌(Collapsed) 요소는 폭을 0으로 재므로 숨김(Hidden)으로 바꾼 뒤 잰다.
# 전에는 앞 배치에서 숨긴 이름이 폭 0으로 들어가 끝 맞춤 · 겹침 판단을 비껴갔다: 오른쪽 끝을 넘어 잘리고,
# 1분마다 다시 놓을 때 숨긴 이름과 보인 이름이 번갈아 바뀌었다(11-22 실사용 보고 3)
function Measure-WtTimelinePart($Element, [Windows.Size]$Size) {
    if ($Element.Visibility -eq 'Collapsed') { $Element.Visibility = 'Hidden' }
    $Element.Measure($Size)
    $Element.DesiredSize.Width
}

function Set-WtTimelineLayout($Timeline) {
    $state = $Timeline.Tag
    $width = if ($Timeline.ActualWidth -gt 0) { $Timeline.ActualWidth } else { 584 }
    $span = $state.End - $state.Start
    $state.Rail.Width = $width
    $state.Work.Width = $width * ($state.WorkEnd - $state.WorkStart) / $span
    [Windows.Controls.Canvas]::SetLeft($state.Work, $width * ($state.WorkStart - $state.Start) / $span)
    foreach ($tick in $state.Ticks) {
        $x = $width * ($tick.Minute - $state.Start) / $span
        [Windows.Controls.Canvas]::SetLeft($tick.Text, [Math]::Clamp($x - 12, 0, $width - 24))
    }
    # 막대는 두 줄까지 쌓고, 넘치면 숨긴 뒤 오른쪽에 +n으로 묶는다.
    # [Math]::Max · Min의 첫 값은 0.0처럼 실수로 쓴다: PowerShell은 Max(0, 636.67)을 정수 판으로 불러 637을 돌려주고,
    # 올림된 이름 자리가 오른쪽 끝을 넘어 숨겨졌다(11-22 재확인, 배율 150%)
    $ends =@([double]::NegativeInfinity, [double]::NegativeInfinity); $hidden = [Collections.Generic.List[object]]::new(); $placed = [Collections.Generic.List[object]]::new()
    foreach ($event in $state.Events) {
        $left = [Math]::Clamp($event.Start, $state.Start, $state.End); $right = [Math]::Clamp($event.End, $state.Start, $state.End)
        $barWidth = [Math]::Max(10.0, $width * ($right - $left) / $span)
        $x = [Math]::Min($width - $barWidth, $width * ($left - $state.Start) / $span)
        $lane = if ($x -ge $ends[0]) { 0 } elseif ($x -ge $ends[1]) { 1 } else { -1 }
        if ($lane -lt 0) {
            $event.Button.Visibility = 'Collapsed'; $event.Caption.Visibility = 'Collapsed'
            if ($event.Alarm) { $event.Alarm.Visibility = 'Collapsed' }
            $hidden.Add($event); continue
        }
        $ends[$lane] = $x + $barWidth
        $event.Button.Visibility = 'Visible'; if ($event.Alarm) { $event.Alarm.Visibility = 'Visible' }
        $placed.Add(@{ Event = $event; X = $x; Width = $barWidth; Lane = $lane })
    }
    $stacked = @($placed | Where-Object { $_.Lane -eq 1 }).Count -gt 0
    $infinite = [Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity)
    foreach ($item in $placed) {
        $event = $item.Event; $button = $event.Button
        $button.Width = $item.Width; $button.Height = if ($stacked) { 8 } else { 14 }
        if ($button.Content) { $button.Content.Width = $item.Width }  # 범위 밖 표시를 양 끝에 맞춘다.
        $top = if ($stacked) { 46 + $item.Lane * 8 } else { 47 }
        [Windows.Controls.Canvas]::SetLeft($button, $item.X); [Windows.Controls.Canvas]::SetTop($button, $top)
        if ($event.Alarm) {
            # 알람 종은 막대 바로 뒤다. 막대가 오른쪽 끝까지 가서 자리가 없으면 막대 바로 앞에 두고,
            # 앞도 같은 줄의 다른 막대에 걸리면 그리지 않는다(알람은 툴팁에 있다). 막대 범위 밖으로 나가지 않는다
            $alarm = $event.Alarm
            $alarmWidth = Measure-WtTimelinePart $alarm $infinite
            $alarmX = $item.X + $item.Width
            if ($alarmX + $alarmWidth -gt $width + 0.01) {
                $alarmX = $item.X - $alarmWidth
                $blocked = $alarmX -lt -0.01 -or @($placed | Where-Object { $_.Lane -eq $item.Lane -and -not [object]::ReferenceEquals($_, $item) -and
                        $_.X -lt $item.X -and $_.X + $_.Width -gt $alarmX + 0.01 }).Count
                if ($blocked) { $alarmX = $null }
            }
            $alarm.Visibility = if ($null -eq $alarmX) { 'Collapsed' } else { 'Visible' }
            if ($null -ne $alarmX) { [Windows.Controls.Canvas]::SetLeft($alarm, $alarmX); [Windows.Controls.Canvas]::SetTop($alarm, $top - 2) }
        }
        $event.Caption.MaxWidth = $width
        $item.CaptionWidth = Measure-WtTimelinePart $event.Caption $infinite
    }
    # 이름은 막대 시작에 두고, 오른쪽 끝(첫 줄은 +n 앞)을 넘으면 끝에 맞춘다. 앞 이름과 12 안으로 붙으면 둘째 줄, 둘째 줄도 겹치면 쓰지 않는다.
    # +n은 이름 첫 줄의 오른쪽 끝이고, 숨긴 막대와 막대는 보여도 이름을 못 놓은 일정을 함께 센다(11-24 실사용: 넷째 막대 이름이 빠지고 +n에도 없었다).
    # 첫 줄 이름은 +n 앞 12까지만 쓰므로, +n이 생기거나 자릿수가 바뀌면 이름 자리를 다시 정한다(몇 번이면 굳는다)
    $assumed = $hidden.Count; $unnamed = [Collections.Generic.List[object]]::new()
    for ($pass = 0; $pass -lt 4; $pass++) {
        $state.More.Text = "+$assumed"
        $limits = @($width, $width)
        if ($assumed) { $limits[0] = $width - (Measure-WtTimelinePart $state.More $infinite) - 12 }
        $captionEnds = @([double]::NegativeInfinity, [double]::NegativeInfinity); $unnamed.Clear()
        foreach ($item in $placed) {
            $caption = $item.Event.Caption; $captionWidth = $item.CaptionWidth
            $line = -1; $captionX = 0
            for ($l = 0; $l -lt 2 -and $line -lt 0; $l++) {
                $x = [Math]::Max(0.0, [Math]::Min($item.X, $limits[$l] - $captionWidth))
                if ($x -ge $captionEnds[$l] -and $x + $captionWidth -le $limits[$l] + 0.01) { $line = $l; $captionX = $x }
            }
            $caption.Visibility = if ($line -lt 0) { 'Collapsed' } else { 'Visible' }
            if ($line -lt 0) { $unnamed.Add($item.Event); continue }
            $captionEnds[$line] = $captionX + $captionWidth + 12
            [Windows.Controls.Canvas]::SetLeft($caption, $captionX); [Windows.Controls.Canvas]::SetTop($caption, 70 + $line * 18)
        }
        if ($hidden.Count + $unnamed.Count -eq $assumed) { break }
        $assumed = $hidden.Count + $unnamed.Count
    }
    $rest = @(@($hidden) + @($unnamed) | Sort-Object { $_.Start }, { $_.End })
    $state.More.Text = "+$($rest.Count)"; $state.More.ToolTip = @($rest | ForEach-Object { $_.Entry.ToolTip }) -join "`n`n"
    $state.More.Visibility = if ($rest.Count) { 'Visible' } else { 'Collapsed' }
    Set-WtTimelineClock $state $width
}

function Set-WtTimelineClock($state, $width) {
    $minute = ($state.Now - $state.Date.Date).TotalMinutes
    $visible = $minute -ge $state.Start -and $minute -le $state.End
    $state.Line.Visibility = $state.Label.Visibility = if ($visible) { 'Visible' } else { 'Collapsed' }
    if ($visible) {
        $x = $width * ($minute - $state.Start) / ($state.End - $state.Start)
        [Windows.Controls.Canvas]::SetLeft($state.Line, $x - 1)
        [Windows.Controls.Canvas]::SetLeft($state.Label, [Math]::Clamp($x - 48, 0, $width - 96))
        $state.Label.Text = '지금 ' + $state.Now.ToString('HH:mm', [Globalization.CultureInfo]::InvariantCulture)
    }
}

# 표 머리와 목록은 같은 폭을 쓴다. 실제 세로 막대가 보이는 동안만 그 폭을 뺀다.
function Register-WtTableHead($Head, $List, [scriptblock]$OnWidthChanged) {
    $script:tableHeads.Remove($List) | Out-Null
    $script:tableHeads.Add($List, @{ Head = $Head; Padding = $Head.Padding; OnWidthChanged = $OnWidthChanged })
    $List.AddHandler([Windows.Controls.ScrollViewer]::ScrollChangedEvent, [Windows.Controls.ScrollChangedEventHandler]{
        param($s, $e)
        if ($e.ViewportWidthChange -or $e.ViewportHeightChange -or $e.ExtentHeightChange -or $e.ExtentWidthChange) { Update-WtTableHead $s }
    })
    $List.Add_Loaded({ param($s, $e) Update-WtTableHead $s })
    Update-WtTableHead $List
}
function Update-WtTableHead($List) {
    $state = $null
    if (-not $script:tableHeads.TryGetValue($List, [ref]$state)) { return }
    $scroll = $state.Scroll
    if (!$scroll -or !$List.IsAncestorOf($scroll)) { $scroll = $state.Scroll = Get-WtVisualChild $List ([Windows.Controls.ScrollViewer]) }
    $width = 0
    if ($scroll -and $scroll.ComputedVerticalScrollBarVisibility -eq 'Visible') {
        $bar = $scroll.Template.FindName('PART_VerticalScrollBar', $scroll)
        if ($bar) { $width = $bar.ActualWidth; if ($width -le 0) { $width = $bar.Width } }
    }
    $p = $state.Padding
    if ($state.Head.Padding.Right -ne $p.Right + $width) {
        $state.Head.Padding = [Windows.Thickness]::new($p.Left, $p.Top, $p.Right + $width, $p.Bottom)
        if ($state.OnWidthChanged) { & $state.OnWidthChanged $List }
    }
}

# 본문 표의 열 폭(값 문서 8절 메모 「표」). 표는 가로 스크롤 칸 안의 문서에 있다(Markdown.psm1 New-WtMdTableBox):
#   칸 = 블록(BlockUIContainer) > 스크롤(ScrollViewer) > 읽기 전용 상자(RichTextBox) > 문서 > 표
# 열은 그 열의 가장 긴 낱말 폭(칸 좌우 여백 포함, 최대 $script:tableColumnMax)보다 좁히지 않는다.
# 다 들어가면 가로 스크롤을 끄고 열 비율을 지키며 글 폭을 채운다. 안 들어가면 상자 폭을 최소 폭 합으로 두고 표만 가로로 스크롤한다.
$script:tableColumnMax = 360
function Set-WtDocumentTableWidths($Table) {
    if (-not $Table.Tag -or -not $Table.Tag.Weights) { return }
    $box = if ($Table.Parent -is [Windows.Documents.FlowDocument]) { $Table.Parent.Parent }
    $scroll = if ($box -is [Windows.Controls.RichTextBox]) { $box.Parent }
    $holder = if ($scroll -is [Windows.Controls.ScrollViewer]) { $scroll.Parent }
    if ($holder -isnot [Windows.Documents.BlockUIContainer]) { return }   # 칸 밖의 표(다른 곳에서 직접 만든 문서)는 다루지 않는다
    $parent = $holder.Parent
    $inset = $holder.Margin.Left + $holder.Margin.Right + $holder.Padding.Left + $holder.Padding.Right
    while ($parent -and $parent -isnot [Windows.Controls.RichTextBox]) {
        if ($parent -is [Windows.Documents.Block]) {
            $inset += $parent.Padding.Left + $parent.Padding.Right + $parent.Margin.Left + $parent.Margin.Right
        } elseif ($parent -is [Windows.Documents.FlowDocument]) {
            # 리치 텍스트 상자는 문서에 PagePadding 5,0,5,0을 넣는다(상자 Padding -5로 상쇄해 ViewportWidth에는 들어 있다)
            $pad = $parent.PagePadding
            if (-not [double]::IsNaN($pad.Left)) { $inset += $pad.Left + $pad.Right }
        }
        $parent = $parent.Parent
    }
    if (-not $parent -or $parent.ViewportWidth -le 0) { return }
    # 스크롤 칸 폭(= 글 폭에서 둘레 여백을 뺀 폭). 상자의 안쪽 여백 -5가 문서의 PagePadding 5를 상쇄해 표 폭 = 상자 폭이다
    $outer = $parent.ViewportWidth - $inset
    # 1: 반올림 여유. 계산한 폭은 비율(Star)로 넣어 WPF가 실제 폭에 맞추므로 표가 넘쳐 잘리지 않는다
    $edge = $Table.Margin.Left + $Table.Margin.Right + $Table.BorderThickness.Left + $Table.BorderThickness.Right
    $available = $outer - $edge - 1
    if ($available -le 0) { return }
    $n = $Table.Columns.Count
    $minimum = Get-WtDocumentTableMinimum $Table
    $widths = [double[]]::new($n)
    $weights = $Table.Tag.Weights
    $need = ($minimum | Measure-Object -Sum).Sum
    $wide = $need -gt $available
    if ($wide) {
        # 열은 최소 폭 그대로, 상자는 그 합만큼 넓혀 표만 가로로 스크롤한다
        for ($i = 0; $i -lt $n; $i++) { $widths[$i] = $minimum[$i] }
    } else {
        $pending = [Collections.Generic.List[int]]::new()
        for ($i = 0; $i -lt $n; $i++) { $pending.Add($i) }
        $remaining = $available
        while ($pending.Count) {
            $weight = 0.0; foreach ($i in $pending) { $weight += $weights[$i] }
            $small = @($pending | Where-Object { $remaining * $weights[$_] / $weight -lt $minimum[$_] })
            if (-not $small.Count) {
                foreach ($i in $pending) { $widths[$i] = $remaining * $weights[$i] / $weight }
                break
            }
            foreach ($i in $small) { $widths[$i] = $minimum[$i]; $remaining -= $minimum[$i]; [void]$pending.Remove($i) }
        }
    }
    # 비율 값은 합 10으로 맞춘다: 문서 표는 Star 값이 크면(100 안팎부터) 첫 열이 폭을 다 가져가 배치가 깨진다(11-17 실제 화면)
    $sum = ($widths | Measure-Object -Sum).Sum
    for ($i = 0; $i -lt $n; $i++) {
        $star = 10 * $widths[$i] / $sum
        if ([Math]::Abs($Table.Columns[$i].Width.Value - $star) -gt 0.0001 -or -not $Table.Columns[$i].Width.IsStar) {
            $Table.Columns[$i].Width = [Windows.GridLength]::new($star, 'Star')
        }
    }
    # 들어가면 상자는 칸 폭을 그대로 쓰고(가로 스크롤 끔), 넘치면 최소 폭 합 + 테두리 + 반올림 여유만큼 넓힌다
    $bar = if ($wide) { 'Auto' } else { 'Disabled' }
    if ($scroll.HorizontalScrollBarVisibility -ne $bar) {
        # 칸에 다 들어가면 가로 위치를 0으로: 가로 스크롤을 꺼도 WPF는 옮긴 값을 들고 있다가 다시 켜면 되살린다
        if (-not $wide) { $scroll.ScrollToHorizontalOffset(0) }
        $scroll.HorizontalScrollBarVisibility = $bar
    }
    if ($wide) {
        $width = [Math]::Ceiling($need + $edge + 1)
        if ($box.Width -ne $width) { $box.Width = $width }
    } elseif (-not [double]::IsNaN($box.Width)) { $box.ClearValue([Windows.FrameworkElement]::WidthProperty) }
    $Table.Tag.Laid = $true   # 폭을 정했다(가로 위치 되살리기는 이 뒤에, Markdown.psm1 Restore-WtMdTableScroll)
}

# 표 열마다 가장 긴 낱말 폭 + 칸 좌우 여백(최대 $script:tableColumnMax). 글은 그린 뒤 바뀌지 않으므로 글꼴이 같으면 잰 값을 다시 쓴다
function Get-WtDocumentTableMinimum($Table) {
    $key = '{0}|{1}' -f $Table.FontSize, $Table.FontFamily.Source
    if ($Table.Tag.MinimumKey -ceq $key -and $Table.Tag.Minimum) { return , $Table.Tag.Minimum }
    $n = $Table.Columns.Count
    $minimum = [double[]]::new($n)
    $measure = [Windows.Controls.TextBlock]::new()
    $infinite = [Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity)
    foreach ($group in $Table.RowGroups) {
        foreach ($row in $group.Rows) {
            for ($i = 0; $i -lt $n; $i++) {
                $cell = $row.Cells[$i]
                $measure.FontFamily = $cell.FontFamily; $measure.FontSize = $cell.FontSize; $measure.FontWeight = $cell.FontWeight
                $text = [Windows.Documents.TextRange]::new($cell.ContentStart, $cell.ContentEnd).Text
                $side = $cell.Padding.Left + $cell.Padding.Right + $cell.BorderThickness.Left + $cell.BorderThickness.Right
                $minimum[$i] = [Math]::Max($minimum[$i], $side)   # 빈 열도 칸 여백만큼은 남긴다
                foreach ($word in [regex]::Matches($text, '\S+')) {
                    $measure.Text = $word.Value; $measure.Measure($infinite)
                    $minimum[$i] = [Math]::Max($minimum[$i], [Math]::Min($script:tableColumnMax, [Math]::Ceiling($measure.DesiredSize.Width) + $side))
                }
            }
        }
    }
    $Table.Tag.Minimum = $minimum; $Table.Tag.MinimumKey = $key
    , $minimum
}
function Set-WtDocumentTablesLayout($View) {
    function Update-DocumentBlocks($Blocks) {
        foreach ($block in $Blocks) {
            if ($block -is [Windows.Documents.Table]) {
                Set-WtDocumentTableWidths $block
                foreach ($group in $block.RowGroups) { foreach ($row in $group.Rows) { foreach ($cell in $row.Cells) { Update-DocumentBlocks $cell.Blocks } } }
            } elseif ($block -is [Windows.Documents.BlockUIContainer]) {
                # 가로 스크롤 칸 안의 표
                $scroll = $block.Child
                if ($scroll -is [Windows.Controls.ScrollViewer] -and $scroll.Content -is [Windows.Controls.RichTextBox] -and $scroll.Content.Document) {
                    Update-DocumentBlocks $scroll.Content.Document.Blocks
                }
            } elseif ($block -is [Windows.Documents.Section]) { Update-DocumentBlocks $block.Blocks }
            elseif ($block -is [Windows.Documents.List]) { foreach ($item in $block.ListItems) { Update-DocumentBlocks $item.Blocks } }
        }
    }
    Update-DocumentBlocks $View.Document.Blocks
}

# 표(DataGrid)의 고정 폭 열을 글자 크기 배율만큼 넓히거나 좁힌다(디자인 5절 · 7절 표: 글자를 키우면 칸도 같은 비율로).
# 처음 부를 때의 폭(XAML에 적은 배율 1 기준값)을 열마다 기억한다. 나머지 폭(*) 열은 남는 폭을 그대로 쓴다.
# 열은 시각 트리 밖이라 DynamicResource로 묶을 수 없어서, 표를 만들 때 · 글자 크기가 바뀔 때 부른다
$script:columnBase = [Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()
function Set-WtTableColumnScale($Table) {
    $scale = Get-WtFontScale
    foreach ($column in $Table.Columns) {
        $base = $null
        if (-not $script:columnBase.TryGetValue($column, [ref]$base)) {
            if (-not $column.Width.IsAbsolute) { continue }
            $base = [double]$column.Width.Value
            $script:columnBase.Add($column, $base)
        }
        $width = [Math]::Round([double]$base * $scale)
        if ($column.Width.Value -ne $width -or -not $column.Width.IsAbsolute) { $column.Width = [Windows.Controls.DataGridLength]::new($width) }
    }
}
Export-ModuleMember -Function Register-WtTableHead, Update-WtTableHead, Set-WtDocumentTableWidths, Set-WtDocumentTablesLayout, Set-WtTableColumnScale

# 지난 일정은 흐리게, 다음 일정은 진하게, 그 뒤는 옅게 칠한다.
function Update-WtTimelineNow($Timeline, [datetime]$Now = (Get-Date)) {
    $state = $Timeline.Tag; $state.Now = $Now; $nextFound = $false
    $layout = [double]::IsNaN($state.Rail.Width)
    foreach ($event in $state.Events) {
        $entry = $event.Entry
        $past = $(if ($entry.End -gt $entry.Start) { $entry.End } else { $entry.Start }) -le $Now
        $look = if ($past) { 'past' } elseif (-not $nextFound) { 'next' } else { 'later' }
        if ($look -eq 'next') { $nextFound = $true }
        if ($event.Look -ceq $look) { continue }
        $event.Look = $look
        $layout = $true
        Set-WtResource $event.Button Background $(switch ($look) { 'past' { 'B.Border.Strong' } 'next' { 'B.Accent' } default { 'B.Accent.Later' } })
        Set-WtResource $event.Caption Foreground $(switch ($look) { 'past' { 'B.Text.Tertiary' } 'next' { 'B.Text.Primary' } default { 'B.Text.Secondary' } })
        $event.Caption.FontWeight = if ($look -eq 'next') { 'SemiBold' } else { 'Normal' }
    }
    if ($layout) { Set-WtTimelineLayout $Timeline }
    else { Set-WtTimelineClock $state $state.Rail.Width }
}

# 홈 제목 아래 다음 일정 줄. 남은 일정이 없으면 숨긴다.
function New-WtNextEventLine([object[]]$Items) {
    $line = New-WtStack Horizontal 8; $line.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
    $pill = [Windows.Controls.Border]::new(); Set-WtStyle $pill 'Home.NextPill'
    $pill.Child = New-WtText '' 'Home.NextPillText'
    $title = New-WtText '' 'T.Strong'; $title.VerticalAlignment = 'Center'; $title.TextWrapping = 'NoWrap'; $title.TextTrimming = 'CharacterEllipsis'
    [void](Add-WtChild $line $pill); [void](Add-WtChild $line $title)
    $line.Tag = @{ Items = @($Items | Where-Object { -not $_.AllDay } | Sort-Object Start, End, Title); Pill = $pill; Title = $title }
    Update-WtNextEventLine $line
    $line
}

function Update-WtNextEventLine($Line, [datetime]$Now = (Get-Date)) {
    $state = $Line.Tag
    $next = @(Get-WtNextEventItem $state.Items $Now)
    $Line.Visibility = if ($next.Count) { 'Visible' } else { 'Collapsed' }
    if (-not $next.Count) { return }
    $left = [int][Math]::Ceiling(($next[0].Start - $Now).TotalMinutes)
    $state.Pill.Child.Text = if ($left -le 0) { '진행 중' } elseif ($left -lt 60) { "${left}분 후" } elseif ($left % 60) { "$([Math]::Floor($left / 60))시간 $($left % 60)분 후" } else { "$($left / 60)시간 후" }
    $state.Title.Text = $next[0].Start.ToString('HH:mm', [Globalization.CultureInfo]::InvariantCulture) + ' ' + $next[0].Title
}

# 홈과 상태 줄이 같은 회차를 고른다. 끝낸 일정·종일 일정은 다음 일정에서 뺀다.
function Get-WtNextEventItem([object[]]$Items, [datetime]$Now = (Get-Date)) {
    $Items | Where-Object { -not $_.Done -and -not $_.AllDay -and
        $(if ($_.End -gt $_.Start) { $_.End } else { $_.Start }) -gt $Now } |
        Sort-Object Start, End, Title | Select-Object -First 1
}
Export-ModuleMember -Function Get-WtNextEventItem

function New-WtHomePinContextMenu {
    $menu = New-WtContextMenu
    Set-WtStyle $menu 'Home.PinMenu'
    $menu
}

Export-ModuleMember -Function New-WtHomeLayout, New-WtHomePinContextMenu, New-WtHomePinMenuItem, New-WtShortcutCard, New-WtMiniCalendar, New-WtTimeline, Set-WtTimelineLayout, New-WtNextEventLine, Update-WtNextEventLine, Update-WtTimelineNow

# ---- 설정 · 도움말 창 (따로 뜨는 창)
# 앱 창과 같은 32 제목 줄(표식 · 제목 · 최소화 · 최대화 · 닫기) + 본문. 모양은 여기서만 정하고, 내용은 부르는 쪽이 채운다.
# 앱 창이 있으면 Owner로 붙여 함께 숨고 닫히며, 앱 창의 테마 자원을 합친다(New-WtModal과 같음).
# 결과: @{ Window; Title(TextBlock); Body(Border) }. 보이기(Show)는 부르는 쪽이 한다
function New-WtUtilityWindow([string]$Title, [double]$Width = 960, [double]$Height = 680) {
    $xaml = Get-WtUtilityWindowXaml
    $w = ConvertFrom-WtXaml $xaml
    $owner = if (Get-Command Get-WtWindow -ErrorAction Ignore) { Get-WtWindow } else { $null }
    if ($owner -and ($owner.IsVisible -or [Windows.Interop.WindowInteropHelper]::new($owner).Handle -ne [IntPtr]::Zero)) {
        $w.Owner = $owner; $w.Resources.MergedDictionaries.Add($owner.Resources)
    } else { $w.WindowStartupLocation = 'CenterScreen'; $w.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary Table)) }
    $w.Width = $Width; $w.Height = $Height; $w.Title = $Title
    $named = Get-WtNamedElements $w $xaml
    $named.TitleText.Text = $Title
    $named.MinButton.Add_Click({ param($s, $e) [Windows.Window]::GetWindow($s).WindowState = 'Minimized' })
    $named.CloseButton.Add_Click({ param($s, $e) [Windows.Window]::GetWindow($s).Close() })
    $named.MaxButton.Add_Click({
            param($s, $e)
            $win = [Windows.Window]::GetWindow($s)
            $win.WindowState = if ($win.WindowState -eq 'Maximized') { 'Normal' } else { 'Maximized' }
        })
    # 최대화하면 WindowChrome이 창 테두리만큼 화면 밖으로 그리므로 그만큼 안쪽으로 당긴다
    $w.Add_StateChanged({
            param($s, $e)
            $max = $s.WindowState -eq 'Maximized'
            $s.FindName('MaxGlyph').Text = [string][char]$(if ($max) { 0xE923 } else { 0xE922 })
            $s.FindName('MaxButton').ToolTip = if ($max) { '이전 크기로 복원' } else { '최대화' }
            $edge = [Windows.SystemParameters]::WindowResizeBorderThickness
            $s.FindName('Frame').Margin = if ($max) { [Windows.Thickness]::new($edge.Left + 2, $edge.Top + 2, $edge.Right + 2, $edge.Bottom + 2) } else { [Windows.Thickness]::new(0) }
            $outline = $s.FindName('WindowBorder')
            if ($outline) { $outline.BorderThickness = [Windows.Thickness]::new($(if ($max) { 0 } else { 1 })) }
        })
    @{ Window = $w; Title = $named.TitleText; Body = $named.Body }
}

Export-ModuleMember -Function New-WtUtilityWindow

function Get-WtUtilityWindowXaml {
@'
<Window {NS} Width="960" Height="680" MinWidth="720" MinHeight="480" WindowStyle="None" ResizeMode="CanResize" ShowInTaskbar="False"
    WindowStartupLocation="CenterOwner" UseLayoutRounding="True" SnapsToDevicePixels="True" TextOptions.TextFormattingMode="Ideal"
    FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Body}" Foreground="{DynamicResource B.Text.Primary}" Background="{DynamicResource B.Bg.Canvas}">
  <WindowChrome.WindowChrome>
    <WindowChrome CaptionHeight="32" ResizeBorderThickness="6" GlassFrameThickness="0" CornerRadius="0" UseAeroCaptionButtons="False"/>
  </WindowChrome.WindowChrome>
  <Grid x:Name="Frame">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
    <DockPanel Height="{DynamicResource F.Chrome.Height}">
      <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
        <Button x:Name="MinButton" Style="{DynamicResource Btn.Chrome}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="최소화" AutomationProperties.Name="최소화">
          <TextBlock Text="&#xE921;" Style="{DynamicResource T.Icon}" FontSize="10"/>
        </Button>
        <Button x:Name="MaxButton" Style="{DynamicResource Btn.Chrome}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="최대화" AutomationProperties.Name="최대화">
          <TextBlock x:Name="MaxGlyph" Text="&#xE922;" Style="{DynamicResource T.Icon}" FontSize="10"/>
        </Button>
        <Button x:Name="CloseButton" Style="{DynamicResource Btn.Close}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="닫기" AutomationProperties.Name="닫기">
          <TextBlock Text="&#xE8BB;" Style="{DynamicResource T.Icon}" FontSize="10"/>
        </Button>
      </StackPanel>
      <StackPanel Orientation="Horizontal">
        <Border Style="{DynamicResource Shell.Brand}"><TextBlock Text="W" Style="{DynamicResource Shell.BrandLetter}"/></Border>
        <TextBlock x:Name="TitleText" Style="{DynamicResource T.Sub}" Margin="8,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
      </StackPanel>
    </DockPanel>
    <Border x:Name="Body" Grid.Row="1" Margin="8,0,8,8"/>
    <Border x:Name="WindowBorder" Grid.RowSpan="2" BorderBrush="{DynamicResource B.Border.Default}" BorderThickness="1" IsHitTestVisible="False"/>
  </Grid>
</Window>
'@
}


# ---- 편집 모달 창 (다른 탭의 항목 하나를 그 자리에서 보고 고친다, 디자인 7절 「편집 모달 창」)
# 32 제목 줄(표식 · 제목 · 닫기) + 흰 카드(좌우 8) + 아래 줄 48(왼쪽 상태 글 · 오른쪽 단추). 앱 창 가운데에 뜨고 닫을 때까지 앱 창을 막는다(ShowDialog).
# 처음 760 × 600(최소 480 × 360), 크기를 바꿀 수 있다. 화면보다 크면 줄이고 화면 밖으로 나가면 안으로 당긴다.
# 모양은 여기서만 정하고, 카드 안 · 단추 · 닫을 때 할 일은 부르는 탭이 채운다. 보이기(ShowDialog)는 부르는 쪽이 한다
function Get-WtCardModalXaml([switch]$Print) {
    $template=@'
<Window {NS} {SIZE} WindowStyle="None" ResizeMode="CanResize" ShowInTaskbar="False"
    WindowStartupLocation="CenterOwner" UseLayoutRounding="True" SnapsToDevicePixels="True" TextOptions.TextFormattingMode="Ideal"
    FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Body}" Foreground="{DynamicResource B.Text.Primary}" Background="{DynamicResource B.Bg.Canvas}">
  <WindowChrome.WindowChrome>
    <WindowChrome CaptionHeight="32" ResizeBorderThickness="6" GlassFrameThickness="0" CornerRadius="0" UseAeroCaptionButtons="False"/>
  </WindowChrome.WindowChrome>
  <Grid x:Name="Frame">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
    <DockPanel Height="{DynamicResource F.Chrome.Height}">
      <Button x:Name="CloseButton" DockPanel.Dock="Right" Style="{DynamicResource Btn.Close}" WindowChrome.IsHitTestVisibleInChrome="True" IsTabStop="False" ToolTip="닫기 (Esc)" AutomationProperties.Name="창 닫기">
        <TextBlock Text="&#xE8BB;" Style="{DynamicResource T.Icon}" FontSize="10"/>
      </Button>
      <StackPanel Orientation="Horizontal">
        <Border Style="{DynamicResource Shell.Brand}"><TextBlock Text="W" Style="{DynamicResource Shell.BrandLetter}"/></Border>
        <TextBlock x:Name="TitleText" Style="{DynamicResource T.Sub}" Margin="8,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
      </StackPanel>
    </DockPanel>
{BODY}
    <DockPanel Grid.Row="2" Style="{DynamicResource {BAR}}">
      <StackPanel x:Name="Buttons" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center"/>
      <TextBlock x:Name="Status" Style="{DynamicResource EditModal.Status}"/>
    </DockPanel>
    <Border x:Name="WindowBorder" Grid.RowSpan="3" BorderBrush="{DynamicResource B.Border.Default}" BorderThickness="1" IsHitTestVisible="False"/>
  </Grid>
</Window>
'@
    if ($Print) {
        $size='Width="920" Height="760" MinWidth="720" MinHeight="540"'
        $body=Get-WtPrintBodyXaml
        $bar='Print.Bar'
    } else {
        $size='Width="760" Height="600" MinWidth="480" MinHeight="360"'
        $body='    <Border x:Name="Body" Grid.Row="1" Style="{DynamicResource EditModal.Body}"/>'
        $bar='EditModal.Bar'
    }
    $template.Replace('{SIZE}',$size).Replace('{BODY}',$body).Replace('{BAR}',$bar)
}

# 창이 영역 밖으로 나가지 않게 한 자리와 크기: 크기는 영역까지 줄이고, 자리는 영역 안으로 당긴다. @{ Left; Top; Width; Height }
function Get-WtWindowFit([Windows.Rect]$Area, [double]$Left, [double]$Top, [double]$Width, [double]$Height) {
    $w = [Math]::Min($Width, $Area.Width); $h = [Math]::Min($Height, $Area.Height)
    @{ Width = $w; Height = $h
        Left = [Math]::Max($Area.Left, [Math]::Min($Left, $Area.Right - $w)); Top = [Math]::Max($Area.Top, [Math]::Min($Top, $Area.Bottom - $h)) }
}

# 창이 놓인 화면 영역. 창 가운데가 주 모니터 안이면 그 작업 영역(작업 표시줄 위), 아니면 모니터 전체를 이은 영역(다른 모니터로 옮기지 않는다)
function Get-WtWindowArea([double]$Left, [double]$Top, [double]$Width, [double]$Height) {
    $sp = [Windows.SystemParameters]
    $x = $Left + $Width / 2; $y = $Top + $Height / 2
    if ($x -ge 0 -and $x -lt $sp::PrimaryScreenWidth -and $y -ge 0 -and $y -lt $sp::PrimaryScreenHeight) { return $sp::WorkArea }
    [Windows.Rect]::new($sp::VirtualScreenLeft, $sp::VirtualScreenTop, $sp::VirtualScreenWidth, $sp::VirtualScreenHeight)
}

# 결과: @{ Window; Frame(창 안 전체, 검사는 이것을 숨김 호스트에 옮겨 잰다); Title; Body(Border, 카드); Status(TextBlock); Buttons(StackPanel); Close(Button) }
# 제목 줄의 닫기는 창의 Close()를 부른다. 닫아도 되는지는 부르는 탭이 창의 Closing에서 정한다
function New-WtEditModal([string]$Title, [double]$Width = 760, [double]$Height = 600) {
    New-WtCardModal $Title $Width $Height
}

function New-WtCardModal([string]$Title,[double]$Width,[double]$Height,$Owner,[switch]$Print) {
    $xaml=Get-WtCardModalXaml -Print:$Print
    $w=ConvertFrom-WtXaml $xaml
    if (!$Owner.IsVisible -and (Get-Command Get-WtWindow -ErrorAction Ignore)) { $Owner=Get-WtWindow }
    if ($Owner.IsVisible) {
        $w.Owner=$Owner
        $w.Resources.MergedDictionaries.Add($Owner.Resources)
        if ($Owner.Icon) { $w.Icon=$Owner.Icon }
    } else {
        $w.WindowStartupLocation='CenterScreen'
        $w.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
        $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary ($Print ? 'Editor' : 'Base')))
    }
    Set-WtEditModalSize $w $Width $Height
    $w.Title = $Title
    $named = Get-WtNamedElements $w $xaml
    $named.TitleText.Text = $Title
    $named.CloseButton.Add_Click({ param($s, $e) [Windows.Window]::GetWindow($s).Close() })
    # 앱 창이 화면 끝에 걸쳐 있으면 가운데에 띄운 창이 화면 밖으로 나간다. 자리가 정해진 뒤 화면 안으로 당긴다
    $w.Add_Loaded({
            param($s, $e)
            if ($s.WindowState -ne 'Normal') { return }
            $fit = Get-WtWindowFit (Get-WtWindowArea $s.Left $s.Top $s.ActualWidth $s.ActualHeight) $s.Left $s.Top $s.ActualWidth $s.ActualHeight
            if ($fit.Width -lt $s.ActualWidth) { $s.Width = [Math]::Max($s.MinWidth, $fit.Width) }
            if ($fit.Height -lt $s.ActualHeight) { $s.Height = [Math]::Max($s.MinHeight, $fit.Height) }
            if ($fit.Left -ne $s.Left) { $s.Left = $fit.Left }
            if ($fit.Top -ne $s.Top) { $s.Top = $fit.Top }
        })
    $named.Window=$w; $named.Title=$named.TitleText; $named.Close=$named.CloseButton
    foreach ($key in 'TitleText','CloseButton','WindowBorder') { $named.Remove($key) }
    $named
}
function Set-WtEditModalSize($Window,[double]$Width,[double]$Height) {
    $area = [Windows.SystemParameters]::WorkArea
    $Window.Width = [Math]::Max($Window.MinWidth, [Math]::Min($Width, $area.Width - 32))
    $Window.Height = [Math]::Max($Window.MinHeight, [Math]::Min($Height, $area.Height - 32))
    if ($Window.IsLoaded -and $Window.Owner) {
        $owner=$Window.Owner
        $left=$owner.Left+($owner.ActualWidth-$Window.Width)/2
        $top=$owner.Top+($owner.ActualHeight-$Window.Height)/2
        $fit=Get-WtWindowFit (Get-WtWindowArea $left $top $Window.Width $Window.Height) $left $top $Window.Width $Window.Height
        $Window.Left=$fit.Left; $Window.Top=$fit.Top
    }
}
Export-ModuleMember -Function New-WtEditModal, Set-WtEditModalSize, Get-WtWindowFit, Get-WtWindowArea

# ---- 여럿 중 하나 고르기 창 (디자인 7절 「대화상자」의 고르기 목록)
# New-WtModal 위에 두 줄 목록(Pick.List: 제목 + 아랫줄)과 [$Accept] · [닫기]. ↑↓로 고르고 Enter · 두 번 누르기 · [$Accept]로 정한다. Esc · [닫기]는 $null.
# $Rows: @{ Title; Sub; Value }. 고른 줄의 Value를 돌려준다
function Read-WtListChoice([string]$Title, [object[]]$Rows, [string]$Accept = '열기', [string]$ListName = '목록',
    [string]$Note = '', [string]$LeftText = '', [scriptblock]$LeftAction = $null) {
    $dialog = New-WtListChoiceDialog @PSBoundParameters
    [void]$dialog.Window.ShowDialog()
    $dialog.Window.Tag.Result
}

# Read-WtListChoice의 창을 띄우지 않고 만들기만 한다. 검사는 이것으로 본다. 결과: New-WtModal의 것 + List · Accept
function New-WtListChoiceDialog([string]$Title, [object[]]$Rows, [string]$Accept = '열기', [string]$ListName = '목록',
    [string]$Note = '', [string]$LeftText = '', [scriptblock]$LeftAction = $null) {
    $dialog = New-WtModal $Title
    if ($Note) {
        $dialog.Body.Margin = '0,4,0,0'
        $dialog.Note = New-WtText $Note 'T.CaptionMuted'
        $dialog.Note.TextTrimming = 'CharacterEllipsis'
        $dialog.Note.TextWrapping = 'NoWrap'
        $dialog.Note.ToolTip = $Note
        [void](Add-WtChild $dialog.Body $dialog.Note)
    }
    if ($LeftText) {
        $dialog.LeftButton = New-WtButton $LeftText Link
        $dialog.LeftButton.Tag = $LeftAction
        $dialog.LeftButton.Add_Click({ param($s,$e) if ($s.Tag) { & $s.Tag } })
        [void](Add-WtChild $dialog.LeftButtons $dialog.LeftButton)
    }
    $list = [Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Pick.List'
    [Windows.Automation.AutomationProperties]::SetName($list, $ListName)
    $list.ItemsSource = @(foreach ($r in @($Rows)) {
            [pscustomobject]@{ Title = [string]$r.Title; Sub = [string]$r.Sub; Value = $r.Value; Linked = $false; LinkedShown = 'Collapsed'; Selectable = $true }
        })
    $list.SelectedIndex = 0
    [void](Add-WtChild $dialog.Body $list)
    $ok = New-WtButton $Accept -Kind Primary; $ok.IsDefault = $true
    $cancel = New-WtButton '닫기'; $cancel.IsCancel = $true
    [void](Add-WtChild $dialog.Buttons $ok); [void](Add-WtChild $dialog.Buttons $cancel)
    $state = @{ List = $list; Result = $null }
    $dialog.Window.Tag = $state
    $ok.Tag = $dialog.Window; $list.Tag = $dialog.Window
    $pick = {
        param($s, $e)
        $window = $s.Tag; $item = $window.Tag.List.SelectedItem
        if (-not $item) { return }
        $window.Tag.Result = $item.Value
        $window.DialogResult = $true
    }
    $ok.Add_Click($pick)
    $list.Add_MouseDoubleClick($pick)
    # 목록 첫 줄에 포커스를 두어 바로 ↑↓ · Enter를 받는다
    $dialog.Window.Add_ContentRendered({
            param($s, $e)
            $l = $s.Tag.List
            if (-not $l.SelectedItem) { return }
            $l.UpdateLayout()
            $container = $l.ItemContainerGenerator.ContainerFromItem($l.SelectedItem)
            if ($container) { [void]$container.Focus() }
        })
    $dialog.List = $list; $dialog.Accept = $ok; $dialog.Cancel = $cancel
    $dialog
}
# Outlook이 주는 가상 파일. WPF가 풀어 준 스트림과 COM IStream만 읽는다.
function Read-WtClipboardBytes($Source, [int]$Limit) {
    if ($Source -is [byte[]] -and $Source.Length -le $Limit) { return ,$Source }
    $com = $Source -is [Runtime.InteropServices.ComTypes.IStream]
    if (!$com -and $Source -isnot [IO.Stream]) { throw '읽을 수 없는 파일 형식입니다.' }
    $buffer = [byte[]]::new(65536)
    $output = [IO.MemoryStream]::new()
    $count = [IntPtr]::Zero
    try {
        if ($com) { $count = [Runtime.InteropServices.Marshal]::AllocCoTaskMem(4) }
        elseif ($Source.CanSeek) { $Source.Position = 0 }
        do {
            if ($com) {
                $Source.Read($buffer,$buffer.Length,$count)
                $n = [Runtime.InteropServices.Marshal]::ReadInt32($count)
            } else { $n = $Source.Read($buffer,0,$buffer.Length) }
            if ($output.Length + $n -gt $Limit) { throw '파일 크기가 한도를 넘었습니다.' }
            $output.Write($buffer,0,$n)
        } while ($n)
        return ,$output.ToArray()
    } finally {
        if ($com) { [Runtime.InteropServices.Marshal]::FreeCoTaskMem($count) }
        $output.Dispose()
    }
}

function New-WtHtmlClipboardData([string]$Html, [string]$Text) {
    $utf8 = [Text.Encoding]::UTF8
    $format = "Version:0.9`r`nStartHTML:{0:D10}`r`nEndHTML:{1:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{3:D10}`r`n"
    $prefix = '<html><head><meta charset="utf-8"></head><body>' + "`r`n<!--StartFragment-->"
    $suffix = "<!--EndFragment-->`r`n</body></html>"
    $start = $utf8.GetByteCount(($format -f 0,0,0,0))
    $first = $start + $utf8.GetByteCount($prefix)
    $last = $first + $utf8.GetByteCount($Html)
    $end = $last + $utf8.GetByteCount($suffix)
    $header = $format -f $start,$end,$first,$last
    $data = [Windows.DataObject]::new()
    $data.SetData([Windows.DataFormats]::Html,[IO.MemoryStream]::new($utf8.GetBytes($header+$prefix+$Html+$suffix)),$false)
    $data.SetData([Windows.DataFormats]::UnicodeText,$Text,$false)
    $data
}

# 붙여넣기 명령이 받은 자료 하나만 판별한다.
function Get-WtClipboardPayload($Data = $null) {
    if (!$PSBoundParameters.ContainsKey('Data')) { $Data=[Windows.Clipboard]::GetDataObject() }
    $payload=@{Kind='empty'; Paths=[string[]]@(); Text=''; Bytes=[byte[]]@()}
    if ($null -eq $Data) { return $payload }
    if ($Data.GetDataPresent([Windows.DataFormats]::FileDrop)) {
        $paths=$Data.GetData([Windows.DataFormats]::FileDrop)
        if ($paths.Count) { $payload.Kind='files'; $payload.Paths=[string[]]$paths; return $payload }
    }
    if ($Data.GetDataPresent('FileGroupDescriptorW') -and $Data.GetDataPresent('FileContents')) {
        try {
            # FILEGROUPDESCRIPTORW의 개수 4바이트, FILEDESCRIPTORW의 이름 앞 72바이트, WCHAR[260].
            $descriptor = Read-WtClipboardBytes ($Data.GetData('FileGroupDescriptorW')) 596
            if ([BitConverter]::ToUInt32($descriptor,0) -ne 1) { throw '한 파일만 지원합니다.' }
            $name = [Text.Encoding]::Unicode.GetString($descriptor,76,520).Split([char]0)[0]
            if (!$name -or $name -ne [IO.Path]::GetFileName($name)) { throw '파일 이름을 읽을 수 없습니다.' }
            $bytes = Read-WtClipboardBytes ($Data.GetData('FileContents')) 100MB
            if (!$bytes.Length) { throw '빈 파일입니다.' }
            $payload.Kind='file'; $payload.Name=$name; $payload.Bytes=$bytes
            if ($name -like '*.msg') { $payload.Text=[IO.Path]::GetFileNameWithoutExtension($name) }
        } catch {
            $payload.Kind='other'
            $payload.Reason='메일을 바로 붙이지 못했습니다. 바탕 화면으로 끌어 저장한 뒤 그 파일을 붙이세요.'
        }
        return $payload
    }
    if ($Data.GetDataPresent([Windows.DataFormats]::UnicodeText)) {
        $payload.Kind='text'
        $payload.Text=[string]$Data.GetData([Windows.DataFormats]::UnicodeText)
        return $payload
    }
    $bitmap=$null
    if ($Data.GetDataPresent('PNG')) {
        try {
            $png=$Data.GetData('PNG')
            if ($png -is [byte[]]) { $png=[IO.MemoryStream]::new($png,$false) }
            if ($png -is [IO.Stream]) {
                if ($png.CanSeek) { $png.Position=0 }
                $decoder=[Windows.Media.Imaging.PngBitmapDecoder]::new($png,'PreservePixelFormat','OnLoad')
                $bitmap=$decoder.Frames[0]
            }
        } catch { $bitmap=$null }
    }
    if (!$bitmap -and $Data.GetDataPresent([Windows.DataFormats]::Bitmap)) { $bitmap=$Data.GetData([Windows.DataFormats]::Bitmap) }
    $payload.Kind='other'
    if ($bitmap -is [Windows.Media.Imaging.BitmapSource]) {
        $encoder=[Windows.Media.Imaging.PngBitmapEncoder]::new()
        $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
        $stream=[IO.MemoryStream]::new()
        try { $encoder.Save($stream); $payload.Bytes=$stream.ToArray(); $payload.Kind='image' }
        finally { $stream.Dispose() }
    }
    $payload
}
Export-ModuleMember -Function Get-WtClipboardPayload, New-WtHtmlClipboardData
Export-ModuleMember -Function Read-WtListChoice, New-WtListChoiceDialog

# ---- 빠른 적기 창 (단축키로 어디서든 띄우는 작은 창, 디자인 7절 「빠른 적기 창」)
# 32 제목 줄(표식 · 제목 · 닫기) + 흰 카드 하나(좌우 · 아래 8). 처음 560 × 320(최소 360 × 200), 크기는 부르는 쪽이 기억해 다시 준다.
# 늘 맨 위에 있고 앱 창에 붙지 않는다(트레이로 숨었을 때도 뜬다). 작업 표시줄 단추가 있어서 Windows가 앞으로 못 가져오면 깜빡인다.
# 모양은 여기서만 정하고, 카드 안(탭 줄 · 글 칸)은 부르는 탭이 채운다. 보이기(Show) · 자리는 부르는 쪽이 한다(Get-WtCapturePlacement)
function Get-WtCaptureWindowXaml {
@'
<Window {NS} Width="560" Height="320" MinWidth="360" MinHeight="200" WindowStyle="None" ResizeMode="CanResize" ShowInTaskbar="True" Topmost="True"
    ShowActivated="True" WindowStartupLocation="Manual" UseLayoutRounding="True" SnapsToDevicePixels="True" TextOptions.TextFormattingMode="Ideal"
    FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Body}" Foreground="{DynamicResource B.Text.Primary}" Background="{DynamicResource B.Bg.Canvas}">
  <WindowChrome.WindowChrome>
    <WindowChrome CaptionHeight="32" ResizeBorderThickness="6" GlassFrameThickness="0" CornerRadius="0" UseAeroCaptionButtons="False"/>
  </WindowChrome.WindowChrome>
  <Grid x:Name="Frame">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
    <DockPanel Height="{DynamicResource F.Chrome.Height}">
      <Button x:Name="CloseButton" DockPanel.Dock="Right" Style="{DynamicResource Btn.Close}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="닫기 (Esc)" AutomationProperties.Name="닫기">
        <TextBlock Text="&#xE8BB;" Style="{DynamicResource T.Icon}" FontSize="10"/>
      </Button>
      <StackPanel Orientation="Horizontal">
        <Border Style="{DynamicResource Shell.Brand}"><TextBlock Text="W" Style="{DynamicResource Shell.BrandLetter}"/></Border>
        <TextBlock x:Name="TitleText" Style="{DynamicResource T.Sub}" Margin="8,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
      </StackPanel>
    </DockPanel>
    <Border x:Name="Body" Grid.Row="1" Style="{DynamicResource Capture.Body}"/>
    <Border x:Name="WindowBorder" Grid.RowSpan="2" BorderBrush="{DynamicResource B.Border.Default}" BorderThickness="1" IsHitTestVisible="False"/>
  </Grid>
</Window>
'@
}

# 결과: @{ Window; Frame(창 안 전체, 검사는 이것을 숨김 호스트에 옮겨 잰다); Title; Body(Border, 카드); Close(Button) }
# 앱 창이 있으면 그 자원(테마 · 글자 크기)을 합쳐 바꾸면 같이 바뀌고, 아이콘도 같이 쓴다
function New-WtCaptureWindow([string]$Title) {
    $xaml = Get-WtCaptureWindowXaml
    $w = ConvertFrom-WtXaml $xaml
    $main = if (Get-Command Get-WtWindow -ErrorAction Ignore) { Get-WtWindow } else { $null }
    if ($main) {
        $w.Resources.MergedDictionaries.Add($main.Resources)
        if ($main -is [Windows.Window]) {
            $iconBind = [Windows.Data.Binding]::new('Icon')
            $iconBind.Source = $main
            [void]$w.SetBinding([Windows.Window]::IconProperty, $iconBind)
        } elseif ($main.Icon) { $w.Icon = $main.Icon }
    } else { $w.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary Editor)) }
    $w.Title = $Title
    $named = Get-WtNamedElements $w $xaml
    $named.TitleText.Text = $Title
    @{ Window = $w; Frame = $named.Frame; Title = $named.TitleText; Body = $named.Body; Close = $named.CloseButton }
}

# 자리: 작업 영역 가로 가운데, 위에서 96(알람 창이 쌓이는 오른쪽 아래와 겹치지 않게). 작업 영역이 낮으면 위 16까지 올린다. 왼쪽 위 점
function Get-WtCapturePlacement([Windows.Rect]$WorkArea, [double]$Width = 560, [double]$Height = 320) {
    $left = [Math]::Max($WorkArea.Left, [Math]::Round($WorkArea.Left + ($WorkArea.Width - $Width) / 2))
    $top = [Math]::Max($WorkArea.Top + 16, [Math]::Min($WorkArea.Top + 96, $WorkArea.Bottom - 16 - $Height))
    [Windows.Point]::new($left, $top)
}
Export-ModuleMember -Function New-WtCaptureWindow, Get-WtCapturePlacement

# 날짜 고르기. $Popup은 화면 안에 둔 Popup(창의 테마 자원을 물려받게)이고, 고르면 닫고 & $OnPick ([datetime])을 부른다.
# 쉬는 날 · 휴가 표시와 툴팁은 작은 달력과 같은 조회(Get-WtCalendarItems · Get-WtCalendarMark)다. 키: Esc 닫기, PageUp · PageDown 달 이동, 화살표 · Tab · Enter
function New-WtDayPicker($Popup, [scriptblock]$OnPick) {
    [void](Get-WtStyleDictionary Calendar)
    $picker = @{ Popup = $Popup; OnPick = $OnPick; Month = [datetime]::Today; Selected = $null; Today = [datetime]::Today; Days = [Collections.Generic.List[object]]::new(); MonthText = $null }
    $panel = [Windows.Controls.Border]::new(); Set-WtStyle $panel 'Picker.Panel'; $panel.Tag = $picker
    $col = New-WtStack
    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Picker.Head'
    foreach ($step in -1, 1) {
        $tip = if ($step -lt 0) { '이전 달 (PageUp)' } else { '다음 달 (PageDown)' }
        $b = New-WtButton '' -Kind Icon -Icon $(if ($step -lt 0) { 0xE76B } else { 0xE76C }) -ToolTip $tip
        [Windows.Automation.AutomationProperties]::SetName($b, $tip)
        $b.Tag = @{ Picker = $picker; Step = $step }
        $b.Add_Click({ param($s, $e) $s.Tag.Picker.Month = $s.Tag.Picker.Month.AddMonths($s.Tag.Step); Update-WtDayPicker $s.Tag.Picker })
        [Windows.Controls.DockPanel]::SetDock($b, $(if ($step -lt 0) { 'Left' } else { 'Right' }))
        [void]$head.Children.Add($b)
    }
    $picker.MonthText = New-WtText '' 'Picker.Year'; [void]$head.Children.Add($picker.MonthText)
    $week = [Windows.Controls.Primitives.UniformGrid]::new(); Set-WtStyle $week 'Picker.Week'
    foreach ($name in '일', '월', '화', '수', '목', '금', '토') { $text = New-WtText $name 'T.CaptionMuted'; $text.TextAlignment = 'Center'; [void]$week.Children.Add($text) }
    $grid = [Windows.Controls.Primitives.UniformGrid]::new(); $grid.Columns = 7; $grid.Rows = 6
    [Windows.Input.KeyboardNavigation]::SetDirectionalNavigation($grid, [Windows.Input.KeyboardNavigationMode]::Contained)
    for ($i = 0; $i -lt 42; $i++) {
        $b = [Windows.Controls.Button]::new(); Set-WtStyle $b 'Home.CalendarDay'
        $circle = [Windows.Controls.Border]::new(); Set-WtStyle $circle 'Picker.DayCircle'
        $number = New-WtText '' 'T.Sub'; $number.TextAlignment = 'Center'; $number.VerticalAlignment = 'Center'
        $circle.Child = $number; $b.Content = $circle
        $day = @{ Picker = $picker; Date = [datetime]::Today; Button = $b; Circle = $circle; Number = $number }
        $b.Tag = $day
        $b.Add_Click({ param($s, $e) $p = $s.Tag.Picker; $p.Popup.IsOpen = $false; & $p.OnPick $s.Tag.Date })
        [void]$grid.Children.Add($b); $picker.Days.Add($day)
    }
    $todayLink = New-WtButton '오늘' -Kind Link; Set-WtStyle $todayLink 'Picker.Today'; $todayLink.Tag = $picker
    $todayLink.Add_Click({ param($s, $e) $p = $s.Tag; $p.Popup.IsOpen = $false; & $p.OnPick $p.Today })
    foreach ($x in $head, $week, $grid, $todayLink) { [void]$col.Children.Add($x) }
    $panel.Child = $col
    $panel.Add_PreviewKeyDown({ param($s, $e) if (Invoke-WtDayPickerKey $s.Tag $e.Key) { $e.Handled = $true } })
    $Popup.Child = $panel
    $picker
}
function Invoke-WtDayPickerKey($Picker, $Key) {
    if ($Key -eq [Windows.Input.Key]::Escape) { $Picker.Popup.IsOpen = $false; return $true }
    $step = Get-WtPageStep $Key
    if (-not $step) { return $false }
    $Picker.Month = $Picker.Month.AddMonths($step); Update-WtDayPicker $Picker
    $true
}
function Update-WtDayPicker($Picker) {
    $first = [datetime]::new($Picker.Month.Year, $Picker.Month.Month, 1)
    $start = $first.AddDays(-[int]$first.DayOfWeek)
    $Picker.MonthText.Text = Format-WtDate $first 'yyyy년 M월'
    $calendar = Get-WtCalendarItems -From $start -To $start.AddDays(41)
    for ($i = 0; $i -lt 42; $i++) {
        $day = $Picker.Days[$i]; $date = $start.AddDays($i); $day.Date = $date
        $dayBucket = if ($calendar.Days -and $i -lt $calendar.Days.Count -and $calendar.Days[$i].Date -eq $date) { $calendar.Days[$i].Items } else { $calendar.Items }
        $mark = Get-WtCalendarMark $date $dayBucket
        $inMonth = $date.Month -eq $first.Month; $chosen = $null -ne $Picker.Selected -and $date -eq $Picker.Selected.Date
        $painted = $inMonth -and $mark.Kind
        $day.Number.Text = [string]$date.Day
        Set-WtResource $day.Number FontWeight $(if ($date -eq $Picker.Today.Date) { 'F.BodyStrong.Weight' } else { 'F.Caption.Weight' })
        Set-WtResource $day.Number Foreground $(if ($chosen) { 'B.OnAccent' } elseif (-not $inMonth) { 'B.Text.Disabled' } elseif ($painted) { $mark.Fore } elseif ($date.DayOfWeek -in 'Saturday', 'Sunday') { 'B.Text.Tertiary' } else { 'B.Text.Primary' })
        if ($chosen) { Set-WtResource $day.Circle Background 'B.Accent' } elseif ($painted) { Set-WtResource $day.Circle Background $mark.Back } else { $day.Circle.ClearValue([Windows.Controls.Border]::BackgroundProperty) }
        $label = Format-WtDate $date -Kind text
        $day.Button.ToolTip = if ($mark.ToolTip) { "$label`n$($mark.ToolTip)" } else { $label }
        [Windows.Automation.AutomationProperties]::SetName($day.Button, (ConvertTo-WtDateText $date))
    }
}
# 고른 날($Selected, 없으면 오늘)의 달로 열고 그 날 칸에 포커스를 둔다
function Open-WtDayPicker($Picker, $Selected, [datetime]$Today) {
    $Picker.Selected = $Selected; $Picker.Today = $Today
    $Picker.Month = if ($null -ne $Selected) { $Selected } else { $Today }
    Update-WtDayPicker $Picker
    Show-WtPopup $Picker.Popup
    $want = if ($null -ne $Selected) { $Selected.Date } else { $Today.Date }
    $target = @($Picker.Days | Where-Object { $_.Date -eq $want })[0].Button
    [void]$target.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]({ [void]$target.Focus() }.GetNewClosure()))
}

# 작업계획서 표의 고정 폭 열을 글자 크기 배율만큼 넓히거나 좁힌다(디자인 7절 표와 같은 규칙). 기준 폭은 스타일 사전의 Plan.Col.*
function Set-WtPlanColumns($Root) {
    $scale = Get-WtFontScale
    $styles = Get-WtStyleDictionary Document
    foreach ($name in 'Label', 'Side', 'Sign', 'Step', 'Time', 'Who') {
        $Root.Resources["Plan.Col.$name"] = [Windows.GridLength]::new([Math]::Round($styles["Plan.Col.$name"].Value * $scale))
    }
}
Export-ModuleMember -Function New-WtDayPicker, Update-WtDayPicker, Open-WtDayPicker, Invoke-WtDayPickerKey, Set-WtPlanColumns

# 기본 컨트롤이 먼저 처리한 Esc는 창에 오지 않는다. 남아 있는 펼침만 한 번 닫는다.
function Close-WtOpenTransient($Root) {
    if ($Root -is [Windows.Controls.Primitives.Popup] -and $Root.IsOpen) { $Root.IsOpen = $false; return $true }
    if ($Root -is [Windows.Controls.ComboBox] -and $Root.IsDropDownOpen) { $Root.IsDropDownOpen = $false; return $true }
    if ($Root -is [Windows.Controls.MenuItem] -and $Root.IsSubmenuOpen) { $Root.IsSubmenuOpen = $false; return $true }
    if ($Root -is [Windows.FrameworkElement] -and $Root.ContextMenu -and $Root.ContextMenu.IsOpen) { $Root.ContextMenu.IsOpen = $false; return $true }
    foreach ($child in [Windows.LogicalTreeHelper]::GetChildren($Root)) {
        if ($child -is [Windows.DependencyObject] -and (Close-WtOpenTransient $child)) { return $true }
    }
    $false
}
Export-ModuleMember -Function Close-WtOpenTransient

# ---- 펼침 면 (디자인 7절 「펼침 면」)
# 단추 아래에 여는 면 하나. $Owner(Grid)에 붙여 화면의 자원을 물려받게 한다. 내용은 부르는 쪽이 넣고 다시 그린다.
# 결과: @{ Popup; Panel; Anchor; IsOpen; First(열 때 포커스를 줄 요소); OnClose }
$script:popupProbe = $null   # 숨김 검사는 이것을 넣어 화면에 펼침 창을 띄우지 않는다
function Show-WtPopup($Popup) { if ($script:popupProbe) { & $script:popupProbe $Popup } else { $Popup.IsOpen = $true } }
function New-WtFly($Owner, $Content, [double]$Width, [switch]$Plain) {
    $popup = [Windows.Controls.Primitives.Popup]::new()
    $popup.StaysOpen = $false; $popup.AllowsTransparency = $true; $popup.Focusable = $false
    $panel = [Windows.Controls.Border]::new(); Set-WtStyle $panel 'Fly'
    if ($Width) { $panel.Width = $Width }
    if ($Plain) { $panel.Padding = [Windows.Thickness]::new(0) }
    $panel.Child = $Content; $popup.Child = $panel
    [void]$Owner.Children.Add($popup)
    $fly = @{ Popup = $popup; Panel = $panel; Anchor = $null; Right = $false; IsOpen = $false; First = $null; OnClose = $null; ClosedAt = 0L; Held = $null }
    $popup.Tag = $panel.Tag = $fly
    # 자리는 여기서 직접 정한다. Windows 기본 자리는 위로 뒤집을 때도 4를 아래로 밀어 단추를 덮고, 작업 표시줄 위까지 쓴다
    $places = ${function:Get-WtFlyPlaces}
    $popup.Placement = 'Custom'
    $popup.CustomPopupPlacementCallback = [Windows.Controls.Primitives.CustomPopupPlacementCallback]{ param($Size, $Target, $Offset) & $places $fly $Size $Target }.GetNewClosure()
    $popup.Add_Closed({
            param($s, $e)
            $f = $s.Tag
            if (-not $f.IsOpen) { return }
            $f.IsOpen = $false; $f.ClosedAt = [Environment]::TickCount64
            if (Test-WtPressOn $f.Anchor) { Watch-WtFlyPress $f }
            if ($f.OnClose) { & $f.OnClose $f }
        })
    $panel.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Escape') { $e.Handled = $true; Close-WtFly $s.Tag -Focus } })
    $fly
}
# 단추 아래 4. 작업 영역(작업 표시줄 위)에 다 들어가지 않고 위가 더 넓으면 단추 위 4
function Test-WtFlyAbove([Windows.Rect]$Area, [Windows.Rect]$Anchor, [double]$Height) {
    $below = $Area.Bottom - $Anchor.Bottom - 4
    $Height -gt $below -and $Anchor.Top - $Area.Top - 4 -gt $below
}
# 놓을 자리 둘을 먼저 쓸 것부터. Popup이 주는 크기와 받는 자리는 모두 화면 픽셀이고 단추의 왼쪽 위가 기준이다
function Get-WtFlyPlaces($Fly, [Windows.Size]$Size, [Windows.Size]$Target) {
    $anchor = $Fly.Anchor
    $scale = if ($anchor.ActualWidth) { $Target.Width / $anchor.ActualWidth } else { 1 }
    $corner = $anchor.PointToScreen([Windows.Point]::new(0, 0))
    $rect = [Windows.Rect]::new($corner.X / $scale, $corner.Y / $scale, $Target.Width / $scale, $Target.Height / $scale)
    $x = if ($Fly.Right) { $Target.Width - $Size.Width } else { 0 }
    $below = [Windows.Controls.Primitives.CustomPopupPlacement]::new([Windows.Point]::new($x, $Target.Height + 4 * $scale), 'Horizontal')
    $above = [Windows.Controls.Primitives.CustomPopupPlacement]::new([Windows.Point]::new($x, -$Size.Height - 4 * $scale), 'Horizontal')
    if (Test-WtFlyAbove (Get-WtWindowArea $rect.X $rect.Y $rect.Width $rect.Height) $rect ($Size.Height / $scale)) { $above; $below } else { $below; $above }
}
# 마우스 왼쪽 단추로 그 요소를 누르고 있는지. 검사가 바꿔 끼운다
function Test-WtPressOn($Element) {
    [Windows.Input.Mouse]::LeftButton -eq 'Pressed' -and [Windows.Rect]::new($Element.RenderSize).Contains([Windows.Input.Mouse]::GetPosition($Element))
}
# 연 단추를 눌러서 닫혔다. 뗄 때 오는 클릭이 다시 열지 않게, 뗄 때까지 얼마나 걸리든 기억한다
function Watch-WtFlyPress($Fly) {
    if (-not $Fly.Held) {
        $Fly.Held = New-WtPollTimer { param($s, $e) if ([Windows.Input.Mouse]::LeftButton -ne 'Pressed') { $s.Stop() } }
        $Fly.Held.Interval = [TimeSpan]::FromMilliseconds(50)
    }
    $Fly.Held.Start()
}
# 같은 단추를 다시 누르면 닫는다. 열었으면 $true. 바깥 누름으로 방금 닫힌 그 단추의 클릭도 닫기로 친다
function Open-WtFly($Fly, $Anchor, [switch]$Right) {
    $same = [object]::ReferenceEquals($Fly.Anchor, $Anchor)
    $held = [bool]$Fly.Held.IsEnabled
    if ($held) { $Fly.Held.Stop() }
    if ($Fly.IsOpen) { Close-WtFly $Fly; if ($same) { return $false } }
    elseif ($same -and ($held -or [Environment]::TickCount64 - $Fly.ClosedAt -lt 200)) { $Fly.ClosedAt = 0L; return $false }
    $Fly.Anchor = $Anchor; $Fly.Right = [bool]$Right
    $popup = $Fly.Popup; $popup.PlacementTarget = $Anchor
    $Fly.IsOpen = $true
    Show-WtPopup $popup
    $focus = {
        if (-not $Fly.IsOpen) { return }
        if ($Fly.First) { [void]$Fly.First.Focus(); if ($Fly.First -is [Windows.Controls.TextBox]) { $Fly.First.SelectAll() } }
        else { [void]$Fly.Panel.MoveFocus([Windows.Input.TraversalRequest]::new('First')) }
    }.GetNewClosure()
    [void]$popup.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]$focus)
    $true
}
function Close-WtFly($Fly, [switch]$Focus) {
    if (-not $Fly -or -not $Fly.IsOpen) { return }
    $Fly.IsOpen = $false; $Fly.ClosedAt = 0L
    $Fly.Popup.IsOpen = $false
    if ($Fly.OnClose) { & $Fly.OnClose $Fly }
    if ($Focus -and $Fly.Anchor) { [void]$Fly.Anchor.Focus() }
}
# 펼침 면의 줄: 글 + 오른쪽 덧글. -On이면 고른 줄(바탕 + 막대)
function New-WtFlyItem([string]$Text, [string]$Note, [switch]$On) {
    $item = [Windows.Controls.Button]::new(); Set-WtStyle $item $(if ($On) { 'Fly.Item.On' } else { 'Fly.Item' })
    [Windows.Automation.AutomationProperties]::SetName($item, $Text)
    $dock = [Windows.Controls.DockPanel]::new()
    if ($Note) {
        $sub = New-WtText $Note 'T.CaptionMuted'; $sub.VerticalAlignment = 'Center'; $sub.Margin = '8,0,0,0'
        [Windows.Controls.DockPanel]::SetDock($sub, 'Right'); [void]$dock.Children.Add($sub)
    }
    $label = [Windows.Controls.TextBlock]::new(); $label.Text = $Text; $label.TextTrimming = 'CharacterEllipsis'; $label.VerticalAlignment = 'Center'
    [void]$dock.Children.Add($label)
    $item.Content = $dock
    $item
}
function New-WtFlyCheck([string]$Text, [bool]$Checked) {
    $check = [Windows.Controls.CheckBox]::new(); Set-WtStyle $check 'Fly.Check'
    $label = [Windows.Controls.TextBlock]::new(); $label.Text = $Text; $label.TextTrimming = 'CharacterEllipsis'
    $check.Content = $label; $check.IsChecked = $Checked
    [Windows.Automation.AutomationProperties]::SetName($check, $Text)
    $check
}

# 구역 머리(디자인 7절): 이름 · 덧글 … 동작. 동작은 Add-WtSectionAction으로 넣는다. 결과: @{ Root; Title; Note; Actions }
function New-WtSectionHead([string]$Title, [string]$Note) {
    $root = [Windows.Controls.DockPanel]::new(); Set-WtStyle $root 'Section.Head'
    $actions = New-WtStack Horizontal 4; $actions.Margin = '8,0,-5,0'; $actions.VerticalAlignment = 'Center'
    [Windows.Controls.DockPanel]::SetDock($actions, 'Right'); [void]$root.Children.Add($actions)
    $left = New-WtStack Horizontal 8; $left.VerticalAlignment = 'Center'
    $name = New-WtText $Title 'T.Strong'; $name.TextWrapping = 'NoWrap'
    $sub = New-WtText $Note 'T.CaptionMuted'; $sub.VerticalAlignment = 'Center'; [Windows.Documents.Typography]::SetNumeralAlignment($sub, 'Tabular')
    [void](Add-WtChild $left $name); [void](Add-WtChild $left $sub); [void]$root.Children.Add($left)
    @{ Root = $root; Title = $name; Note = $sub; Actions = $actions }
}
function Add-WtSectionAction($Head, [string]$Text, [scriptblock]$OnClick, $Value, [string]$ToolTip, [switch]$Muted) {
    $link = New-WtButton $Text -ToolTip $ToolTip; Set-WtStyle $link $(if ($Muted) { 'Checklist.ActionLinkMuted' } else { 'Checklist.ActionLink' })
    $link.Tag = @{ OnClick = $OnClick; Value = $Value }
    $link.Add_Click({ param($s, $e) & $s.Tag.OnClick $s.Tag.Value })
    [Windows.Automation.AutomationProperties]::SetName($link, $Text)
    Add-WtChild $Head.Actions $link
}

# 보이는 컬럼만으로 표 한 줄의 틀을 만든다. 값은 줄(ListBoxItem)의 Tag에 둔 표시용 객체에서 읽는다.
# $Columns: @{ Field; Width(열 폭 자원 이름, 비면 나머지); Kind = main | sub | number | names | note | copy | act; Tint(글자 뒤 색); Tip(색이나 names의 툴팁 칸 이름) }
#   copy · act는 누르는 값(Table.Copy · Table.Act)이다. 단추의 Tag가 Field이고 누름은 목록에서 ButtonBase.Click으로 받는다
# $MutedBy: 그 칸이 True인 줄은 main 글을 흐리게. -FromItem: Tag 대신 목록의 항목을 그대로 읽는다
function New-WtRowTemplate([object[]]$Columns, [string]$MutedBy, [switch]$FromItem) {
    $styles = @{ main = 'Table.Cell'; sub = 'Table.CellSub'; number = 'Ticket.Number'; names = 'Table.Names'; note = 'Table.Note'; copy = 'Table.Copy'; act = 'Table.Act' }
    $widths = [Text.StringBuilder]::new(); $cells = [Text.StringBuilder]::new(); $i = 0
    foreach ($c in $Columns) {
        $width = if ($c.Width) { "{DynamicResource $($c.Width)}" } else { '*' }
        [void]$widths.Append("<ColumnDefinition Width=`"$width`"/>")
        if ($c.Tint) {
            [void]$cells.Append("<Border Grid.Column=`"$i`" Style=`"{DynamicResource Tint.Cell}`" Background=`"{Binding $($c.Tint)}`" ToolTip=`"{Binding $($c.Tip)}`"><TextBlock Style=`"{DynamicResource Tint.Text}`" Text=`"{Binding $($c.Field)}`"/></Border>")
        } elseif ($c.Kind -in 'copy', 'act') {
            [void]$cells.Append("<Button Grid.Column=`"$i`" Style=`"{DynamicResource $($styles[$c.Kind])}`" Tag=`"$($c.Field)`" Content=`"{Binding $($c.Field)}`"/>")
        } else {
            $name = if ($c.Kind -eq 'main') { ' x:Name="Main"' } else { '' }
            $tip = if ($c.Tip) { $c.Tip } else { $c.Field }
            [void]$cells.Append("<TextBlock$name Grid.Column=`"$i`" Style=`"{DynamicResource $($styles[$c.Kind])}`" Text=`"{Binding $($c.Field)}`" ToolTip=`"{Binding $tip}`"/>")
        }
        $i++
    }
    $muted = if ($MutedBy) { "<DataTemplate.Triggers><DataTrigger Binding=`"{Binding Tag.$MutedBy, RelativeSource={RelativeSource AncestorType=ListBoxItem}}`" Value=`"True`"><Setter TargetName=`"Main`" Property=`"Foreground`" Value=`"{DynamicResource B.Text.Tertiary}`"/></DataTrigger></DataTemplate.Triggers>" }
    $from = if ($FromItem) { 'Content' } else { 'Tag' }
    ConvertFrom-WtXaml "<DataTemplate {NS}><Grid DataContext=`"{Binding $from, RelativeSource={RelativeSource AncestorType=ListBoxItem}}`"><Grid.ColumnDefinitions>$widths</Grid.ColumnDefinitions>$cells</Grid>$muted</DataTemplate>"
}

# ---- 고치는 줄 (디자인 7절 「고치는 줄」)
<#
줄 목록을 그 자리에서 고치고 옮기고 뺀다. $Lines의 줄은 @{ Text; Note; At; … }이고 바꾼 값은 바로 그 목록에 들어간다.
  -Notes      글 아래에 여러 줄 참고 칸을 같이 둔다
  Check       { param($Text, $Line) } → 받을 수 없으면 이유 글 (선택)
  OnError     { param($Reason) } 이유를 보일 자리. 빈 글이면 지운다 (선택)
  OnEdge      { param($Line, $Step) } 맨 끝에서 한 번 더 옮길 때 (선택)
  OnChange    { } 줄이 바뀔 때마다 (선택)
고친 줄에는 Own = $true를 남긴다(템플릿을 바꿔도 직접 쓴 줄은 남기려고). 저장 앞에서 Complete-WtLineEditor를 부르면 치던 줄도 들어간다
#>
function New-WtLineEditor([Collections.Generic.List[object]]$Lines, [string]$AddHint = '줄 추가', [string]$RemoveTip = '줄 빼기', [switch]$Notes, [int]$MaxLength = 200) {
    $root = New-WtStack; $rows = New-WtStack; [void]$root.Children.Add($rows)
    $ed = @{ Root = $root; Rows = $rows; Lines = $Lines; RemoveTip = $RemoveTip; Notes = [bool]$Notes; MaxLength = $MaxLength; Editing = $null; Box = $null; NoteBox = $null; Add = $null
        Check = $null; OnError = $null; OnEdge = $null; OnChange = $null }
    $add = [Windows.Controls.Border]::new(); Set-WtStyle $add 'Line.Row'; $add.Background = [Windows.Media.Brushes]::Transparent
    $dock = [Windows.Controls.DockPanel]::new(); [void]$dock.Children.Add((New-WtLineMark 0xE710))
    $slot = [Windows.Controls.Grid]::new(); $slot.Margin = '10,0,0,0'
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input.Bare'; $box.Margin = '-2,0,0,0'; $box.MaxLength = $MaxLength
    [Windows.Automation.AutomationProperties]::SetName($box, $AddHint)
    $hint = New-WtText $AddHint 'Line.AddHint'
    [void]$slot.Children.Add($box); [void]$slot.Children.Add($hint); [void]$dock.Children.Add($slot); $add.Child = $dock; [void]$root.Children.Add($add)
    $box.Tag = @{ Editor = $ed; Hint = $hint }
    $box.Add_TextChanged({ param($s, $e) $s.Tag.Hint.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' } })
    $box.Add_PreviewKeyDown({
            param($s, $e)
            if ($e.Key -ne 'Return') { return }
            $e.Handled = $true
            $ed = $s.Tag.Editor; $line = Add-WtLineText $ed
            if ($line -and $ed.Notes -and (Get-WtKeyModifiers) -eq 'Shift') { Open-WtLine $ed $line -Note }
        })
    $ed.Add = $box
    Update-WtLineEditor $ed
    $ed
}
function New-WtLineMark([int]$Glyph) {
    $cell = [Windows.Controls.Grid]::new(); $cell.Width = 16; $cell.Height = 32; $cell.VerticalAlignment = 'Top'
    if ($Glyph) { $mark = New-WtIcon $Glyph; Set-WtStyle $mark 'Line.Glyph' } else { $mark = [Windows.Shapes.Ellipse]::new(); Set-WtStyle $mark 'Line.Dot' }
    [void]$cell.Children.Add($mark); [Windows.Controls.DockPanel]::SetDock($cell, 'Left')
    $cell
}
function New-WtLineRow($Editor, $Line) {
    $row = [Windows.Controls.Border]::new(); Set-WtStyle $row 'Line.Row'
    $state = @{ Editor = $Editor; Line = $Line; Text = $null; Remove = $null }; $row.Tag = $state
    $dock = [Windows.Controls.DockPanel]::new(); [void]$dock.Children.Add((New-WtLineMark $(if ($Line.At) { 0xE73E } else { 0 })))
    $remove = New-WtButton '' -Kind Icon -Icon 0xE711 -ToolTip $Editor.RemoveTip; $remove.Content.FontSize = 10; Set-WtStyle $remove 'Row.Remove'
    $remove.VerticalAlignment = 'Top'; $remove.Margin = '4,2,0,2'; $remove.Tag = $state
    [Windows.Automation.AutomationProperties]::SetName($remove, "$($Line.Text) 빼기")
    $remove.Add_Click({ param($s, $e) Remove-WtLine $s.Tag.Editor $s.Tag.Line })
    [Windows.Controls.DockPanel]::SetDock($remove, 'Right'); [void]$dock.Children.Add($remove); $state.Remove = $remove
    if ([object]::ReferenceEquals($Editor.Editing, $Line)) {
        $row.Background = [Windows.Media.Brushes]::Transparent
        $frame = [Windows.Controls.Border]::new(); Set-WtStyle $frame 'Line.Box'; $fields = New-WtStack; $frame.Child = $fields
        $frame.Margin = '0,2,0,2'
        $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input.Bare'; $box.Text = [string]$Line.Text; $box.MaxLength = $Editor.MaxLength
        [Windows.Automation.AutomationProperties]::SetName($box, '줄 글'); [void]$fields.Children.Add($box); $Editor.Box = $box; $Editor.NoteBox = $null
        if ($Editor.Notes) {
            $slot = [Windows.Controls.Grid]::new(); $slot.Margin = '0,2,0,2'
            $note = [Windows.Controls.TextBox]::new(); Set-WtStyle $note 'Line.Note'; $note.Text = [string]$Line.Note; $note.MaxLength = 4000
            [Windows.Automation.AutomationProperties]::SetName($note, '참고 (마크다운)')
            $hint = New-WtText '참고 (마크다운)' 'Line.NoteHint'; $hint.Visibility = if ($note.Text) { 'Collapsed' } else { 'Visible' }; $note.Tag = $hint
            $note.Add_TextChanged({ param($s, $e) $s.Tag.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' } })
            [void]$slot.Children.Add($note); [void]$slot.Children.Add($hint); [void]$fields.Children.Add($slot); $Editor.NoteBox = $note
        }
        [void]$dock.Children.Add($frame)
        # 다른 곳을 누르면 넣고 접는다. 다른 줄을 누른 것이면 그 줄이 먼저 접는다
        $row.Add_IsKeyboardFocusWithinChanged({
                param($s, $e)
                if ($e.NewValue) { return }
                [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action[object]]{
                        param($r)
                        $st = $r.Tag
                        if ([object]::ReferenceEquals($st.Editor.Editing, $st.Line) -and -not $r.IsKeyboardFocusWithin -and $r.IsVisible) { [void](Close-WtLine $st.Editor) }
                    }, $s)
            })
        $row.Add_PreviewKeyDown({ param($s, $e) Invoke-WtLineKey $s.Tag $e })
    } else {
        $text = [Windows.Controls.Button]::new(); Set-WtStyle $text 'Line.Text'; $text.Margin = '10,0,0,0'; $text.Tag = $state
        [Windows.Automation.AutomationProperties]::SetName($text, [string]$Line.Text)
        $body = New-WtStack; $label = New-WtText ([string]$Line.Text); [void]$body.Children.Add($label)
        $first = if ($Editor.Notes) { @(([string]$Line.Note -split '\r?\n') | Where-Object { $_.Trim() })[0] }
        if ($first) { [void]$body.Children.Add((New-WtText $first.Trim() 'Line.Preview')) }
        $text.Content = $body
        $text.Add_Click({ param($s, $e) Open-WtLine $s.Tag.Editor $s.Tag.Line })
        $text.Add_PreviewKeyDown({ param($s, $e) Invoke-WtLineKey $s.Tag $e })
        [void]$dock.Children.Add($text); $state.Text = $text
    }
    $row.Child = $dock
    $row
}
function Invoke-WtLineKey($State, $KeyEvent) {
    $ed = $State.Editor; $line = $State.Line
    $key = if ($KeyEvent.Key -eq 'System') { $KeyEvent.SystemKey } else { $KeyEvent.Key }
    $mods = Get-WtKeyModifiers; $editing = [object]::ReferenceEquals($ed.Editing, $line)
    if ($mods -eq 'Alt' -and $key -in 'Up', 'Down') { $KeyEvent.Handled = $true; Move-WtLine $ed $line $(if ($key -eq 'Up') { -1 } else { 1 }); return }
    if (-not $editing) { return }
    if ($key -eq 'Escape') { $KeyEvent.Handled = $true; [void](Close-WtLine $ed -Discard -Focus) }
    elseif ($key -eq 'Return' -and [object]::ReferenceEquals($KeyEvent.OriginalSource, $ed.Box)) {
        $KeyEvent.Handled = $true
        if ($mods -eq 'Shift' -and $ed.NoteBox) { [void]$ed.NoteBox.Focus(); $ed.NoteBox.Select($ed.NoteBox.Text.Length, 0) } else { [void](Close-WtLine $ed -Focus) }
    }
}
function Update-WtLineEditor($Editor) {
    $Editor.Rows.Children.Clear()
    foreach ($line in $Editor.Lines) { [void]$Editor.Rows.Children.Add((New-WtLineRow $Editor $line)) }
}
# 한 줄만 다시 그린다(보는 줄 ↔ 고치는 줄). 다른 줄과 스크롤 자리는 그대로
function Reset-WtLineRow($Editor, $Line) {
    $at = $Editor.Lines.IndexOf($Line)
    if ($at -lt 0 -or $at -ge $Editor.Rows.Children.Count) { return }
    $row = New-WtLineRow $Editor $Line
    $Editor.Rows.Children.RemoveAt($at); $Editor.Rows.Children.Insert($at, $row)
    $row
}
function Open-WtLine($Editor, $Line, [switch]$Note) {
    if ($Editor.Editing -and -not (Close-WtLine $Editor)) { return }
    if ($Editor.Lines.IndexOf($Line) -lt 0) { return }
    $Editor.Editing = $Line
    $row = Reset-WtLineRow $Editor $Line
    $row.UpdateLayout(); $row.BringIntoView()
    if ($Note -and $Editor.NoteBox) { [void]$Editor.NoteBox.Focus(); $Editor.NoteBox.Select($Editor.NoteBox.Text.Length, 0) }
    else { [void]$Editor.Box.Focus(); $Editor.Box.SelectAll() }
}
# 고치던 줄을 접는다. 둘 다 비우면 그 줄을 뺀다. 받을 수 없는 글이면 고치던 채로 두고 $false
function Close-WtLine($Editor, [switch]$Discard, [switch]$Focus) {
    $line = $Editor.Editing
    if (-not $line) { return $true }
    $text = $Editor.Box.Text.Trim(); $note = if ($Editor.NoteBox) { $Editor.NoteBox.Text.TrimEnd() } else { [string]$line.Note }
    if (-not $Discard) {
        if (-not $text -and ($note -and $Editor.NoteBox)) { $text = [string]$line.Text }
        if ($text -and -not (Test-WtLineText $Editor $text $line)) { [void]$Editor.Box.Focus(); return $false }
    }
    $Editor.Editing = $null
    if (-not $Discard -and -not $text) { Remove-WtLine $Editor $line; if ($Focus) { [void]$Editor.Add.Focus() }; return $true }
    if (-not $Discard -and ($text -cne [string]$line.Text -or $note -cne [string]$line.Note)) {
        $line.Text = $text; $line.Note = $note; $line.Own = $true
        if ($Editor.OnChange) { & $Editor.OnChange }
    }
    $row = Reset-WtLineRow $Editor $line
    if ($Focus -and $row) { $row.UpdateLayout(); [void]$row.Tag.Text.Focus() }
    $true
}
function Test-WtLineText($Editor, [string]$Text, $Line) {
    $reason = if ($Editor.Check) { [string](& $Editor.Check $Text $Line) } else { '' }
    if ($Editor.OnError) { & $Editor.OnError $reason }
    -not $reason
}
function Remove-WtLine($Editor, $Line) {
    if ([object]::ReferenceEquals($Editor.Editing, $Line)) { $Editor.Editing = $null }
    $at = $Editor.Lines.IndexOf($Line)
    if ($at -lt 0) { return }
    $Editor.Lines.RemoveAt($at); $Editor.Rows.Children.RemoveAt($at)
    if ($Editor.OnError) { & $Editor.OnError '' }
    if ($Editor.OnChange) { & $Editor.OnChange }
}
function Move-WtLine($Editor, $Line, [int]$Step) {
    if ($Editor.Editing -and -not (Close-WtLine $Editor)) { return }
    $at = $Editor.Lines.IndexOf($Line); $to = $at + $Step
    if ($at -lt 0) { return }
    if ($to -lt 0 -or $to -ge $Editor.Lines.Count) { if ($Editor.OnEdge) { & $Editor.OnEdge $Line $Step }; return }
    $Editor.Lines.RemoveAt($at); $Editor.Lines.Insert($to, $Line)
    $row = $Editor.Rows.Children[$at]; $Editor.Rows.Children.RemoveAt($at); $Editor.Rows.Children.Insert($to, $row)
    $row.UpdateLayout(); $row.BringIntoView(); if ($row.Tag.Text) { [void]$row.Tag.Text.Focus() }
    if ($Editor.OnChange) { & $Editor.OnChange }
}
# 더하는 칸에 쓴 글을 줄로 만든다. 비었거나 받을 수 없으면 아무것도 돌려주지 않는다
function Add-WtLineText($Editor) {
    $text = $Editor.Add.Text.Trim()
    if (-not $text -or -not (Test-WtLineText $Editor $text $null)) { return }
    $line = @{ Text = $text; Note = ''; At = $null; Own = $true }
    if ($Editor.NewLine) { & $Editor.NewLine $line }
    $Editor.Lines.Add($line); [void]$Editor.Rows.Children.Add((New-WtLineRow $Editor $line)); $Editor.Add.Clear()
    $Editor.Add.BringIntoView()
    if ($Editor.OnChange) { & $Editor.OnChange }
    $line
}
function Complete-WtLineEditor($Editor) {
    if (-not (Close-WtLine $Editor)) { return $false }
    if ($Editor.Add.Text.Trim()) { return $null -ne (Add-WtLineText $Editor) }
    $true
}
Export-ModuleMember -Function Show-WtPopup, New-WtFly, Open-WtFly, Close-WtFly, New-WtFlyItem, New-WtFlyCheck, New-WtSectionHead, Add-WtSectionAction, New-WtRowTemplate,
    New-WtLineEditor, Update-WtLineEditor, Open-WtLine, Close-WtLine, Remove-WtLine, Move-WtLine, Add-WtLineText, Complete-WtLineEditor, New-WtCardModal

# ---- 인쇄 미리보기 · 설정 모달 창
# 32 제목 줄(표식 · 제목 · 닫기) + 왼쪽 미리보기 카드 · 오른쪽 인쇄 설정 카드(280) + 아래 56 상태/단추 줄.
# 처음 920 × 760(최소 720 × 540), 크기를 바꿀 수 있다. 화면보다 크면 작업 영역에 맞춘다.
function Get-WtPrintBodyXaml {
@'
    <Grid Grid.Row="1" Margin="8,0,8,0">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*" MinWidth="360"/><ColumnDefinition Width="8"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
      <Border Grid.Column="0" Style="{DynamicResource Print.PreviewCard}">
        <Grid>
          <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
          <Border x:Name="PreviewCanvas" Style="{DynamicResource Print.Canvas}">
            <ScrollViewer x:Name="PreviewScroll" HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Auto" Background="Transparent" Padding="16">
              <Border x:Name="PaperHost" Style="{DynamicResource Print.PaperFrame}"/>
            </ScrollViewer>
          </Border>
          <DockPanel Grid.Row="1" Style="{DynamicResource Print.ToolBar}">
            <StackPanel DockPanel.Dock="Left" Orientation="Horizontal" VerticalAlignment="Center">
              <Button x:Name="PrevPage" Style="{DynamicResource Print.ToolBtn}" ToolTip="이전 쪽" AutomationProperties.Name="이전 쪽">
                <TextBlock Text="&#xE76B;" Style="{DynamicResource T.Icon}" FontSize="12"/>
              </Button>
              <TextBlock x:Name="PageInfo" Style="{DynamicResource Print.PageInfo}" Text="1 / 1 쪽"/>
              <Button x:Name="NextPage" Style="{DynamicResource Print.ToolBtn}" ToolTip="다음 쪽" AutomationProperties.Name="다음 쪽">
                <TextBlock Text="&#xE76C;" Style="{DynamicResource T.Icon}" FontSize="12"/>
              </Button>
            </StackPanel>
            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center" HorizontalAlignment="Right">
              <Button x:Name="ZoomOut" Style="{DynamicResource Print.ToolBtn}" Content="−" ToolTip="축소" AutomationProperties.Name="축소"/>
              <TextBlock x:Name="ZoomText" Style="{DynamicResource Print.ZoomText}" Text="100%"/>
              <Button x:Name="ZoomIn" Style="{DynamicResource Print.ToolBtn}" Content="+" ToolTip="확대" AutomationProperties.Name="확대"/>
              <Button x:Name="ZoomFit" Style="{DynamicResource Print.FitBtn}" Content="쪽 맞춤" ToolTip="미리보기 영역에 맞춤" AutomationProperties.Name="쪽 맞춤"/>
            </StackPanel>
          </DockPanel>
        </Grid>
      </Border>
      <Border Grid.Column="2" Style="{DynamicResource Print.SettingsCard}">
        <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
          <StackPanel x:Name="SettingsBody" Style="{DynamicResource Print.SettingsBody}"/>
        </ScrollViewer>
      </Border>
    </Grid>
'@
}

function New-WtPrintModal([string]$Title, [double]$Width = 920, [double]$Height = 760, $Owner = $null) {
    [void](Get-WtStyleDictionary Editor)
    New-WtCardModal $Title $Width $Height $Owner -Print
}
Export-ModuleMember -Function New-WtPrintModal
