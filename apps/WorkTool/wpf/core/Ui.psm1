# 공통 부품. 버튼 · 입력 칸 · 카드 · 메뉴 항목 같은 모양은 여기서만 정한다.
# 기능(애드온) 모듈은 아래 New-Wt* 함수와 스타일 이름만 쓰고, 색 값이나 글꼴 이름을 직접 쓰지 않는다.
# 색 · 크기는 Theme.psm1의 리소스(B.* · F.* · Font.*)를 DynamicResource로 참조해서, 테마를 바꾸면 바로 반영된다.

$ErrorActionPreference = 'Stop'

$script:ns = 'xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"'
$script:tableHeads = [System.Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()

# 스타일 모음. 색은 Style.Triggers에서 바꾼다 (템플릿 트리거로 바꾸면 BasedOn 스타일에서 덮어쓸 수 없어서).
$script:stylesXaml = @'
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
  <Style x:Key="T.Strong" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="FontSize" Value="{DynamicResource F.BodyStrong}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.BodyStrong.LineHeight}"/>

  </Style>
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
  <Style x:Key="Panel.Surface" TargetType="Border" BasedOn="{StaticResource Card}">
    <Setter Property="Padding" Value="0"/>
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
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/>
      </Trigger>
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
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Accent.Hover}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Accent.Pressed}"/>
      </Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Btn.Danger" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderBrush" Value="Transparent"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/>
      </Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="Transparent"/>
        <Setter Property="BorderBrush" Value="Transparent"/>
        <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
        <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Btn.Link" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderBrush" Value="Transparent"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="Padding" Value="12,0"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/>
      </Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="Transparent"/>
        <Setter Property="BorderBrush" Value="Transparent"/>
        <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
        <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Btn.Icon" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderBrush" Value="Transparent"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Width" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="MinHeight" Value="0"/>
    <Setter Property="Padding" Value="0"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/>
      </Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="Transparent"/>
        <Setter Property="BorderBrush" Value="Transparent"/>
        <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
        <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Sidebar.Collapse" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 업무 오른쪽 설명: 공용 보조 칸(Shell.SidePanel) 안의 내용. 안쪽 좌우 16 -->
  <Style x:Key="Workflows.HelpBody" TargetType="StackPanel"><Setter Property="Margin" Value="16,0,16,12"/></Style>
  <Style x:Key="Btn.Chrome" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="46"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Control}"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/>
      </Trigger>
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
  <Style x:Key="T.TitleActionIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}">
    <Setter Property="FontSize" Value="14"/>
  </Style>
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
  <Style x:Key="Utility.PageHeader" TargetType="DockPanel">
    <Setter Property="Margin" Value="8,12,0,12"/>
  </Style>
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
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/>
      </Trigger>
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

  <Style x:Key="Seg" TargetType="RadioButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton"><Border Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/></Border></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/>
      </Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
      <Trigger Property="IsChecked" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
      </Trigger>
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

  <!-- 편집 칸: 카드 안을 채우는 테두리 없는 여러 줄 입력 (메모 본문 등) -->
  <!-- 문서처럼 이어 쓰는 면이라 포커스 테두리 · 강조선을 그리지 않는다(커서가 표시). 11-17 승호: 줄 둘레 파란 네모가 어색 -->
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
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/></Trigger><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="0,0,0,2"/></Trigger></Style.Triggers>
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

  <DataTemplate x:Key="Memo.Item">
    <StackPanel>
      <DockPanel>
        <TextBlock DockPanel.Dock="Right" Text="&#xE718;" Visibility="{Binding PinShown}" Style="{DynamicResource T.Icon}" FontSize="12" Foreground="{DynamicResource B.Text.Tertiary}" Margin="8,0,0,0" VerticalAlignment="Center" ToolTip="고정"/>
        <TextBlock Text="{Binding Title}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
      </DockPanel>
      <TextBlock Text="{Binding Sub}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
    </StackPanel>
  </DataTemplate>
  <Style x:Key="Memo.List" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.Item}"/>
    <Setter Property="ItemContainerStyle" Value="{DynamicResource Memo.Row}"/>

  </Style>

  <!-- 메모 칸(pane): 맨 위 탭 줄이 카드 가장자리에 붙도록 안쪽 여백 없는 카드 -->
  <Style x:Key="Memo.Pane" TargetType="Border" BasedOn="{StaticResource Card}">
    <Setter Property="Padding" Value="0"/>
  </Style>
  <Style x:Key="Memo.TabBar" TargetType="Border">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.MemoTabBar}"/>
    <Setter Property="Padding" Value="9,6,8,6"/>

  </Style>
  <!-- 메모 탭 폭: 글자에 맞추되 최소 · 최대 폭 안. 줄에 다 안 들어가면 메모 화면이 넓은 탭부터 MaxWidth를 최소 폭까지 낮춘다 -->
  <sys:Double x:Key="F.MemoTab.MinWidth">120</sys:Double>
  <sys:Double x:Key="F.MemoTab.MaxWidth">240</sys:Double>
  <!-- 메모 탭 하나. 선택 표시는 바탕 + 아래 가운데 막대(3 × 16). 막대 색은 BorderBrush로 받는다
       Memo.Tab: 선택 안 됨 · Memo.Tab.Current: 포커스가 있는 칸의 지금 탭 · Memo.Tab.Selected: 다른 칸의 지금 탭(덜 강조) -->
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
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/>
      </Trigger>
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
  <Style x:Key="Memo.ViewPick" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="BorderThickness" Value="0"/><Setter Property="Background" Value="Transparent"/><Setter Property="Padding" Value="4,0"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/><Setter Property="HorizontalAlignment" Value="Left"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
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
      <DataTrigger Binding="{Binding Sub}" Value="">
        <Setter TargetName="Sub" Property="Visibility" Value="Collapsed"/>
      </DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Memo.QuickList" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.QuickItem}"/>
    <Setter Property="MaxHeight" Value="400"/>
    <Setter Property="Margin" Value="0,8,0,0"/>
  </Style>
  <!-- 카드 안 머리줄 56: 문서 · 활성 작업. 일정 · 근태는 전용 스타일에 같은 값을 쓴다 -->
  <Style x:Key="Card.Head" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="16,0,16,0"/></Style>
  <Style x:Key="Card.Body" TargetType="Grid"><Setter Property="Margin" Value="16,0,16,0"/></Style>
  <Style x:Key="Card.Foot" TargetType="DockPanel"><Setter Property="Margin" Value="16,8,16,12"/></Style>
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
            <Trigger Property="IsChecked" Value="True">
              <Setter TargetName="Glyph" Property="Text" Value="&#xE70D;"/>
            </Trigger>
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
            <Trigger Property="IsExpanded" Value="True">
              <Setter TargetName="ItemsHost" Property="Visibility" Value="Visible"/>
            </Trigger>
            <Trigger Property="HasItems" Value="False">
              <Setter TargetName="Expander" Property="Visibility" Value="Hidden"/>
            </Trigger>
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
      <Border x:Name="HitArea" Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}">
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

  <!-- 스크롤 막대: 화살표 없이 둥근 손잡이만 (막대 폭 12 · 손잡이 8). 키 없는 스타일이라 창 안의 모든 스크롤에 쓰인다 -->
  <Style x:Key="Scroll.Thumb" TargetType="Thumb">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="Thumb">
          <Border x:Name="Bd" Background="{DynamicResource B.InputBorder}" CornerRadius="4"/>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True">
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.SubText}"/>
            </Trigger>
            <Trigger Property="IsDragging" Value="True">
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Text}"/>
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
            <Track x:Name="PART_Track" IsDirectionReversed="True" Margin="2">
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
                <Track x:Name="PART_Track" Margin="2">
                  <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource Scroll.Page}" Command="ScrollBar.PageLeftCommand"/></Track.DecreaseRepeatButton>
                  <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource Scroll.Page}" Command="ScrollBar.PageRightCommand"/></Track.IncreaseRepeatButton>
                  <Track.Thumb><Thumb Style="{StaticResource Scroll.Thumb}"/></Track.Thumb>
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
  <Style x:Key="Md.P" TargetType="Paragraph">
    <Setter Property="Margin" Value="0,0,0,12"/>
  </Style>
  <Style x:Key="Md.PTight" TargetType="Paragraph">
    <Setter Property="Margin" Value="0"/>
  </Style>
  <Style x:Key="Md.H1" TargetType="Paragraph">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H1}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H1.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.H1.LineHeight}"/>
    <Setter Property="Margin" Value="0,24,0,12"/>
  </Style>
  <Style x:Key="Md.H2" TargetType="Paragraph" BasedOn="{StaticResource Md.H1}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H2}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H2.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.H2.LineHeight}"/>
    <Setter Property="Margin" Value="0,24,0,8"/>
  </Style>
  <Style x:Key="Md.H3" TargetType="Paragraph" BasedOn="{StaticResource Md.H2}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H3}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H3.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.H3.LineHeight}"/>
    <Setter Property="Margin" Value="0,16,0,8"/>
  </Style>
  <Style x:Key="Md.H4" TargetType="Paragraph" BasedOn="{StaticResource Md.H2}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H4}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H4.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.H4.LineHeight}"/>
    <Setter Property="Margin" Value="0,16,0,4"/>
  </Style>
  <Style x:Key="Md.H5" TargetType="Paragraph" BasedOn="{StaticResource Md.H4}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H5}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H5.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.H5.LineHeight}"/>
  </Style>
  <Style x:Key="Md.H6" TargetType="Paragraph" BasedOn="{StaticResource Md.H5}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H6}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H6.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.H6.LineHeight}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.SubText}"/>
  </Style>
  <Style x:Key="Md.List" TargetType="List">
    <Setter Property="Margin" Value="0,0,0,12"/>
    <Setter Property="Padding" Value="24,0,0,0"/>
  </Style>
  <Style x:Key="Md.ListNested" TargetType="List" BasedOn="{StaticResource Md.List}">
    <Setter Property="Margin" Value="0,4,0,0"/>
  </Style>
  <Style x:Key="Md.ListItem" TargetType="ListItem">
    <Setter Property="Margin" Value="0,0,0,4"/>
  </Style>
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
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="TextDecorations" Value="Underline"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Md.CodeBlock" TargetType="Section">
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Padding" Value="12,0,8,12"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
  </Style>
  <Style x:Key="Md.CodeHead" TargetType="BlockUIContainer">
    <Setter Property="Margin" Value="0"/>
  </Style>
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
  <Style x:Key="Md.Mark" TargetType="Span">
    <Setter Property="Background" Value="{DynamicResource B.Md.Mark}"/>
  </Style>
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
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Foreground" Value="{DynamicResource B.AccentHover}"/>
      </Trigger>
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
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Hover}"/>
      </Trigger>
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
  <Style x:Key="Md.Hr" TargetType="BlockUIContainer">
    <Setter Property="Margin" Value="0,8,0,20"/>
  </Style>
  <Style x:Key="Md.Figure" TargetType="BlockUIContainer">
    <Setter Property="Margin" Value="0,0,0,12"/>
  </Style>
  <Style x:Key="Md.FigureTight" TargetType="BlockUIContainer">
    <Setter Property="Margin" Value="0"/>
  </Style>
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
  <Style x:Key="Md.TableBox" TargetType="BlockUIContainer">
    <Setter Property="Margin" Value="0,0,0,12"/>
  </Style>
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
  <Style x:Key="Md.PropValue" TargetType="TableCell">
    <Setter Property="Padding" Value="12,4"/>
  </Style>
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
  <Style x:Key="Memo.IslandH1" TargetType="TextBox" BasedOn="{StaticResource Memo.Island}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H1}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H1.Weight}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.H1.LineHeight}"/>
  </Style>
  <Style x:Key="Memo.IslandH2" TargetType="TextBox" BasedOn="{StaticResource Memo.IslandH1}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H2}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H2.Weight}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.H2.LineHeight}"/>
  </Style>
  <Style x:Key="Memo.IslandH3" TargetType="TextBox" BasedOn="{StaticResource Memo.IslandH2}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H3}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H3.Weight}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.H3.LineHeight}"/>
  </Style>
  <Style x:Key="Memo.IslandH4" TargetType="TextBox" BasedOn="{StaticResource Memo.IslandH2}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H4}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H4.Weight}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.H4.LineHeight}"/>
  </Style>
  <Style x:Key="Memo.IslandH5" TargetType="TextBox" BasedOn="{StaticResource Memo.IslandH4}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H5}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H5.Weight}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.H5.LineHeight}"/>
  </Style>
  <Style x:Key="Memo.IslandH6" TargetType="TextBox" BasedOn="{StaticResource Memo.IslandH5}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H6}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H6.Weight}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.H6.LineHeight}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.SubText}"/>
  </Style>
  <Style x:Key="Memo.IslandCode" TargetType="TextBox" BasedOn="{StaticResource Memo.Island}">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Code}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.Code.LineHeight}"/>
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
    <Setter Property="Padding" Value="12,8"/>
  </Style>
  <!-- 섬을 담는 블록: 그린 문단과 같은 아래 여백 -->
  <Style x:Key="Memo.IslandBox" TargetType="BlockUIContainer">
    <Setter Property="Margin" Value="0,0,0,12"/>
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
      <ControlTemplate.Triggers><DataTrigger Binding="{Binding Selected}" Value="True"><Setter TargetName="SelectionMark" Property="Visibility" Value="Visible"/></DataTrigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Setter Property="MinHeight" Value="32"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <!-- 여기서 닫을 수 없는 줄은 누를 수 없으므로 올림 바탕이 없다(apps/design.md 11장, 값 문서 8절 활성 작업) -->
      <DataTrigger Binding="{Binding CanClose}" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/></DataTrigger>
      <DataTrigger Binding="{Binding Selected}" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></DataTrigger>
    </Style.Triggers>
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
  <Style x:Key="Task.CheckCell" TargetType="DataGridCell" BasedOn="{StaticResource Task.Cell}"><Setter Property="Padding" Value="20,0,0,0"/></Style>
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
  <!-- 설정 행: 라벨↔값 12, 행 사이 12 (값 문서 8절 설정·도움말) -->
  <Style x:Key="Setting.Row" TargetType="Grid"><Setter Property="Margin" Value="0,6"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/></Style>
  <Style x:Key="Setting.Label" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="0,0,12,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Setting.Time" TargetType="TextBox" BasedOn="{StaticResource Input}"><Setter Property="Width" Value="120"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/></Style>
  <!-- 설정 묶음 이름(일반 탭의 「알림」): 위 행과 사이 24(행 아래 6 + 18), F.BodyStrong -->
  <Style x:Key="Setting.Group" TargetType="TextBlock" BasedOn="{StaticResource T.Strong}"><Setter Property="Margin" Value="0,18,0,0"/></Style>
  <Style x:Key="Setting.Combo" TargetType="ComboBox" BasedOn="{StaticResource Combo}"><Setter Property="Width" Value="160"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <Style x:Key="Setting.ComboWide" TargetType="ComboBox" BasedOn="{StaticResource Combo}"><Setter Property="Width" Value="240"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <Style x:Key="Btn.Compact" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/>

  </Style>
  <Style x:Key="Btn.Icon32" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Control}"/>

  </Style>
  <Style x:Key="Btn.Icon.Canvas" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">

    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/>
      </Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Btn.Icon.Subtle" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">

    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Subtle}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Subtle}"/>
      </Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Row.TwoLine" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Row2}"/>

  </Style>
  <!-- 업무 「최근 실행」: 두 줄 행(배지 + 시각 줄) 48. 행 안쪽 12 + 목록 테두리 안쪽 1만큼 좌우로 내밀어 글자가 「최근 실행」 제목과 같은 x에서
       시작한다. 위 12는 제목과의 사이(설명 패널의 사이 12와 같음). 이 여백을 쓰려면 패널에 Add-WtChild 없이 넣는다(Add-WtChild는 여백을 직접 정함) -->
  <Style x:Key="Workflows.RunList" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="Margin" Value="-13,12,-13,0"/>
    <Setter Property="ItemContainerStyle" Value="{StaticResource Row.TwoLine}"/>
  </Style>
  <Style x:Key="Memo.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.MemoRow}"/>
    <!-- 화면 읽기 이름은 메모 제목(없으면 행 객체 글이 읽힘, 11-17 실제 화면 시험에서 발견) -->
    <Setter Property="AutomationProperties.Name" Value="{Binding Title}"/>

  </Style>
  <Style x:Key="T.CaptionMuted" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>

  </Style>
  <Style x:Key="Tabs" TargetType="TabControl">
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabControl">
      <DockPanel KeyboardNavigation.TabNavigation="Local">
        <TabPanel DockPanel.Dock="Top" IsItemsHost="True" Margin="8,0,8,0" KeyboardNavigation.TabIndex="1"/>
        <Border Background="{DynamicResource B.Bg.Surface}" CornerRadius="{DynamicResource F.Radius.Card}">
          <ContentPresenter x:Name="PART_SelectedContentHost" ContentSource="SelectedContent"/>
        </Border>
      </DockPanel>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Tab" TargetType="TabItem">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Tab}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="Transparent"/>
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabItem">
      <Grid><Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}"><ContentPresenter ContentSource="Header" VerticalAlignment="Center"/></Border><Border Height="2" VerticalAlignment="Top" Background="{TemplateBinding BorderBrush}"/></Grid>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger><Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger><Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Checklist.Row" TargetType="CheckBox" BasedOn="{StaticResource Check}">
    <Setter Property="Margin" Value="0"/>
    <Style.Triggers><Trigger Property="IsChecked" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Trigger><Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Checklist.Row.Memo" TargetType="CheckBox" BasedOn="{StaticResource Checklist.Row}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Body}"/>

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
  <!-- 일정 2판: 월 달력·사이드바·편집 폼. 값은 7·8절과 U4/U13. -->
  <!-- 근태 표·폼: 디자인 2판 U14. 탭은 값 대신 이 쓰임새 스타일을 쓴다. -->
  <Style x:Key="Attendance.Page" TargetType="Grid"/>
  <Style x:Key="Attendance.Header" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="16,0,16,0"/></Style>
  <Style x:Key="Attendance.TableHost" TargetType="Grid"><Setter Property="Margin" Value="16,0,16,16"/></Style>
  <Style x:Key="Attendance.Action" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="Height" Value="32"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Attendance.Action.Primary" TargetType="Button" BasedOn="{StaticResource Btn.Primary}"><Setter Property="Height" Value="32"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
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
        <DataGridTextColumn Header="날짜" Binding="{Binding Date}" Width="100" ElementStyle="{StaticResource Attendance.CellText}"/>
        <DataGridTextColumn Header="종류" Binding="{Binding Kind}" Width="88" ElementStyle="{StaticResource Attendance.CellText}"/>
        <DataGridTextColumn Header="시작" Binding="{Binding Start}" Width="64" ElementStyle="{StaticResource Attendance.CellText}"/>
        <DataGridTextColumn Header="끝" Binding="{Binding End}" Width="64" ElementStyle="{StaticResource Attendance.CellText}"/>
        <DataGridTextColumn Header="장소" Binding="{Binding Place}" Width="72" ElementStyle="{StaticResource Attendance.CellText}"/>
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
  <Style x:Key="Schedule.MonthToday" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="Height" Value="32"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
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

  <Style x:Key="Schedule.SideTitle" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="FontSize" Value="{DynamicResource F.Subtitle}"/><Setter Property="FontWeight" Value="{DynamicResource F.Subtitle.Weight}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Schedule.Add" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.SideBody" TargetType="DockPanel"><Setter Property="Margin" Value="16,0,16,16"/></Style>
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
  <Style x:Key="Schedule.LinkRow" TargetType="Button" BasedOn="{StaticResource Schedule.EventRow}"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/></Style>
  <Style x:Key="Schedule.LinkBody" TargetType="DockPanel"><Setter Property="Margin" Value="8,0"/></Style>
  <Style x:Key="Schedule.LinkIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="0,0,8,0"/></Style>
  <Style x:Key="Schedule.LinkTitle" TargetType="TextBlock" BasedOn="{StaticResource Schedule.EventTitle}"/>
  <Style x:Key="Schedule.LinkScope" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Schedule.LinkButtons" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="Margin" Value="0,8,0,0"/></Style>
  <Style x:Key="Schedule.LinkChevron" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="10"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <Style x:Key="Schedule.LinkCount" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.LinkCountIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="0,0,4,0"/></Style>
  <Style x:Key="Schedule.LinkCountText" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="VerticalAlignment" Value="Center"/></Style>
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
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.PickItem}"/>
    <Setter Property="ItemContainerStyle" Value="{StaticResource Memo.PickRow}"/>
    <Setter Property="Height" Value="240"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
  </Style>
  <Style x:Key="Memo.PickEmpty" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="IsHitTestVisible" Value="False"/></Style>
  <!-- 메모 새 창(New-WtSideWindow): 창 바탕 위 흰 카드(가장자리 8, 위 4), 글 위 24 · 좌우 44(창이 480보다 좁으면 20), 제목 F.Memo.H1 -->
  <Style x:Key="SideWindow.Body" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Margin" Value="8,4,8,8"/></Style>
  <!-- 알람 창(core\Notice.psm1, 디자인 7절 「알람 창」): 폭 360 · B.Bg.Raised · 선 1 B.Border.Default · 머리 32 · 누르는 본문 · 단추 줄.
       선 1 안쪽 기준이라 창 가장자리 값에서 1을 뺀다: 머리 왼쪽 16 → 15 · 오른쪽 8 → 7, 본문 좌우 8 → 7, 단추 오른쪽 · 아래 16 → 15 -->
  <Style x:Key="Notice.Frame" TargetType="Border"><Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/></Style>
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
  <Style x:Key="SideWindow.ToolText" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <Style x:Key="SideWindow.ToolIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/></Style>
  <Style x:Key="MemoWindow.Text" TargetType="StackPanel"><Setter Property="Margin" Value="44,24,44,24"/><Setter Property="MaxWidth" Value="680"/></Style>
  <Style x:Key="MemoWindow.TextNarrow" TargetType="StackPanel" BasedOn="{StaticResource MemoWindow.Text}"><Setter Property="Margin" Value="20,24,20,24"/></Style>
  <Style x:Key="MemoWindow.Title" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H1}"/><Setter Property="FontWeight" Value="{DynamicResource F.Memo.H1.Weight}"/><Setter Property="LineHeight" Value="{DynamicResource F.Memo.H1.LineHeight}"/>
  </Style>
  <Style x:Key="MemoWindow.Meta" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="0,4,0,12"/></Style>
  <!-- 빠른 적기 창(New-WtCaptureWindow, 디자인 7절 「빠른 적기 창」): 창 바탕 위 흰 카드(좌우 · 아래 8, 모서리 8) 하나.
       카드 안은 부르는 탭이 채운다: 탭 줄(메모 탭 줄 모양 Memo.TabBar · Memo.Tab) + 글 칸. 본문 글은 메모 본문 단계(F.Memo.Body), 글 안쪽 위 12 · 좌우 16.
       탭 줄 오른쪽: 새 탭 단추(탭과 사이 4) … 상태 글(최소 폭 56, 오른쪽 맞춤) · 사이 4 · 아이콘 단추 28 -->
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
  <!-- 빈 본문의 예시 글자: 본문 글자 자리(안쪽 16 + 편집 칸 글자 여백 2, 위 12)에 겹친다 -->
  <!-- 설정 → 휴무일: 해 이동 줄과 간단한 표(폭 720, 머리 32 · 행 32, 셀 좌우 12, 행 사이 선 B.Border.Muted). 행은 우클릭 · Delete · F2 -->
  <Style x:Key="T.Error" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <Style x:Key="Holiday.Bar" TargetType="DockPanel"><Setter Property="Width" Value="720"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Margin" Value="0,4,0,8"/></Style>
  <Style x:Key="Holiday.Year" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="4,0"/></Style>
  <Style x:Key="Table.Simple" TargetType="StackPanel"><Setter Property="Width" Value="720"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <Style x:Key="Table.Head" TargetType="Border"><Setter Property="Height" Value="32"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="0,0,0,1"/></Style>
  <Style x:Key="Table.HeadText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="12,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Table.Row" TargetType="Border"><Setter Property="MinHeight" Value="32"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="Focusable" Value="True"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Table.Cell" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Margin" Value="12,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Table.CellSub" TargetType="TextBlock" BasedOn="{StaticResource Table.Cell}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/></Style>
  <Style x:Key="Table.Empty" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="12,12,0,0"/></Style>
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
  <Style x:Key="Schedule.ViewTabIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="Width" Value="28"/><Setter Property="TextAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.TableHead" TargetType="Border" BasedOn="{StaticResource Table.Head}"/>
  <Style x:Key="Schedule.TableCheck" TargetType="CheckBox" BasedOn="{StaticResource Check}"><Setter Property="Margin" Value="12,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Schedule.TableRoutineIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="0,0,6,0"/></Style>
  <Style x:Key="Schedule.TableMemoIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="8,0,4,0"/></Style>
  <Style x:Key="Schedule.TableMeta" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <Style x:Key="Schedule.TableWarn" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Icon}"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 할 일 색(디자인 README 「일정」): 배지 = 높이 20 · 모서리 4 · F.Caption, 연한 상태 바탕 + 상태 글자. 기한 지남 = 오류 · 오늘 = 정보 · 마감 임박 = 경고 -->
  <Style x:Key="Schedule.CountBadge" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="{DynamicResource B.Status.Info.Bg}"/></Style>
  <Style x:Key="Schedule.CountBadgeText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Info.Text}"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.DueBadge" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Schedule.TagChip" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Style>
  <Style x:Key="Schedule.TagChipText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Schedule.TableRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row}"><Setter Property="Padding" Value="0"/></Style>
  <!-- 표 · 할 일 줄: 체크 40 · 날짜 120 · 시각 80 · 제목(나머지) · 태그 140 · 기한 88. IsHead면 할 일 묶음 머리(펼침 단추 · 이름 · 개수 배지) -->
  <DataTemplate x:Key="Schedule.TableItem">
    <Grid MinHeight="32">
      <Grid.ColumnDefinitions><ColumnDefinition Width="40"/><ColumnDefinition Width="120"/><ColumnDefinition Width="80"/><ColumnDefinition Width="*"/><ColumnDefinition Width="140"/><ColumnDefinition Width="88"/></Grid.ColumnDefinitions>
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
        <TextBlock DockPanel.Dock="Right" Text="{Binding MemoCount}" Visibility="{Binding MemoShown}" Style="{DynamicResource Schedule.TableMeta}" Margin="0"/>
        <TextBlock DockPanel.Dock="Right" Text="&#xE70B;" Visibility="{Binding MemoShown}" Style="{DynamicResource Schedule.TableMemoIcon}"/>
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
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Schedule.TableList" TargetType="ListBox" BasedOn="{StaticResource List}"><Setter Property="ItemContainerStyle" Value="{StaticResource Schedule.TableRow}"/><Setter Property="ItemTemplate" Value="{StaticResource Schedule.TableItem}"/></Style>
  <!-- 루틴 보기 줄: 이름(나머지) · 규칙 220 · 시각 72 · 오늘 88 · 메모 60. 오늘 88은 「오늘 없음」이 글자 크게에서도 잘리지 않는 폭 -->
  <DataTemplate x:Key="Schedule.RoutineItem">
    <Grid MinHeight="32">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="220"/><ColumnDefinition Width="72"/><ColumnDefinition Width="88"/><ColumnDefinition Width="60"/></Grid.ColumnDefinitions>
      <DockPanel Margin="12,0"><TextBlock Text="&#xE8EE;" Style="{DynamicResource Schedule.TableRoutineIcon}"/><TextBlock x:Name="RoutineName" Text="{Binding Title}" Style="{DynamicResource Table.Cell}" Margin="0"/></DockPanel>
      <TextBlock Grid.Column="1" Text="{Binding RuleText}" Style="{DynamicResource Table.CellSub}"/>
      <TextBlock Grid.Column="2" Text="{Binding TimeText}" Style="{DynamicResource Table.CellSub}"/>
      <TextBlock x:Name="RoutineToday" Grid.Column="3" Text="{Binding TodayText}" Style="{DynamicResource Table.CellSub}"/>
      <StackPanel Grid.Column="4" Orientation="Horizontal" Margin="12,0" Visibility="{Binding MemoShown}"><TextBlock Text="&#xE70B;" Style="{DynamicResource Schedule.TableMemoIcon}" Margin="0,0,4,0"/><TextBlock Text="{Binding MemoCount}" Style="{DynamicResource Schedule.TableMeta}" Margin="0"/></StackPanel>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Problem}" Value="True"><Setter TargetName="RoutineName" Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></DataTrigger>
      <DataTrigger Binding="{Binding TodayStrong}" Value="True"><Setter TargetName="RoutineToday" Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Schedule.RoutineList" TargetType="ListBox" BasedOn="{StaticResource List}"><Setter Property="ItemContainerStyle" Value="{StaticResource Schedule.TableRow}"/><Setter Property="ItemTemplate" Value="{StaticResource Schedule.RoutineItem}"/></Style>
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
  <Style x:Key="Plan.HeadTitle" TargetType="TextBlock" BasedOn="{StaticResource T.Dialog}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Plan.HeadStatus" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="12,0,0,0"/></Style>
  <!-- 문서 아래 한 줄(번호가 바뀜 · 삭제함 + 실행 취소). 문서 위에 겹쳐 떠서 뜨고 사라져도 문서가 밀리지 않는다 -->
  <Style x:Key="Plan.Notice" TargetType="Border"><Setter Property="MinHeight" Value="36"/><Setter Property="Margin" Value="24,0,24,0"/><Setter Property="VerticalAlignment" Value="Bottom"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <Style x:Key="Plan.NoticeText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="MaxHeight" Value="40"/><Setter Property="Margin" Value="0,2"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Plan.NoticeUndo" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="4,0,0,0"/></Style>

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

  <!-- 오른쪽 카드: 확인 · 단계를 오가는 단추(시안: 옅은 바탕 안에서 고른 것만 흰 면 + 선), 확인 묶음, 목차 -->
  <Style x:Key="Plan.SideTabs" TargetType="Border"><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <Style x:Key="Plan.SideTab" TargetType="RadioButton" BasedOn="{StaticResource Seg}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="BorderBrush" Value="Transparent"/><Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton"><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/></Border></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></Trigger></Style.Triggers>
  </Style>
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
  <!-- 날짜 고르기(New-WtDayPicker): 해 · 달 고르기와 같은 면, 작은 달력과 같은 날짜 칸 -->
  <Style x:Key="Picker.Week" TargetType="UniformGrid"><Setter Property="Columns" Value="7"/><Setter Property="Height" Value="20"/></Style>
  <Style x:Key="Picker.DayCircle" TargetType="Border"><Setter Property="Width" Value="22"/><Setter Property="Height" Value="22"/><Setter Property="CornerRadius" Value="11"/></Style>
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

function Get-WtStyleDictionary {
    if (-not $script:styles) {
        foreach ($targetType in [System.Windows.FrameworkElement], [System.Windows.FrameworkContentElement]) {
            if ([System.Windows.Controls.ToolTipService]::InitialShowDelayProperty.GetMetadata($targetType).DefaultValue -ne 400) {
                [System.Windows.Controls.ToolTipService]::InitialShowDelayProperty.OverrideMetadata($targetType, [System.Windows.FrameworkPropertyMetadata]::new(400))
            }
            if ([System.Windows.Controls.ToolTipService]::BetweenShowDelayProperty.GetMetadata($targetType).DefaultValue -ne 100) {
                [System.Windows.Controls.ToolTipService]::BetweenShowDelayProperty.OverrideMetadata($targetType, [System.Windows.FrameworkPropertyMetadata]::new(100))
            }
        }
        $script:styles = [System.Windows.Markup.XamlReader]::Parse($script:stylesXaml.Replace('{NS}', $script:ns))
        # 한 줄 입력 칸에 Tab으로 들어가면 글 전체를 고른다(Select-WtInputOnTab). Input을 바탕으로 한 스타일(시각 · 제목 칸 등)도 같이 받는다.
        # XAML의 EventSetter는 코드 숨김 메서드 이름만 받으므로 스타일을 처음 쓰기 전에 여기서 단다
        $script:styles['Input'].Setters.Add([System.Windows.EventSetter]::new([System.Windows.UIElement]::GotKeyboardFocusEvent,
            [System.Windows.Input.KeyboardFocusChangedEventHandler]{ param($s, $e) Select-WtInputOnTab $s $e }))
        Register-WtMenuGuard
    }
    $script:styles
}

# 갈아 끼우는 화면(탭 화면 · 탭 안 모듈 화면)에 스타일 사전을 둔다. 창의 사전만 쓰면 화면을 떼는 순간 스타일이 풀려
# 스크롤 틀이 새로 만들어지고, 다시 붙였을 때 목록 · 표 · 글 칸이 모두 맨 위로 간다. 화면을 만든 자리에서 한 번 부른다
function Add-WtViewStyles($View) {
    if ($View -isnot [System.Windows.FrameworkElement]) { return }
    $dictionaries = $View.Resources.MergedDictionaries
    if (-not $dictionaries.Contains((Get-WtStyleDictionary))) { $dictionaries.Add((Get-WtStyleDictionary)) }
}

# XAML 문자열을 요소로 만든다. 맨 앞 태그에 {NS}를 쓰면 기본 이름공간으로 바뀐다.
function ConvertFrom-WtXaml([string]$Xaml) {
    [System.Windows.Markup.XamlReader]::Parse($Xaml.Replace('{NS}', $script:ns))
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
    $Element.SetResourceReference([System.Windows.FrameworkElement]::StyleProperty, $Key)
}

# 의존 속성에 테마 리소스를 건다. 예: Set-WtBrush $tb 'Foreground' 'B.SubText'
function Set-WtResource($Element, [string]$Property, [string]$Key) {
    $field = $Element.GetType().GetField("${Property}Property",
        [System.Reflection.BindingFlags]'Public, Static, FlattenHierarchy')
    if (-not $field) { throw "$($Element.GetType().Name)에 $Property 속성이 없습니다." }
    $Element.SetResourceReference($field.GetValue($null), $Key)
}

function New-WtText([string]$Text, [string]$Style = 'T.Body') {
    $t = [System.Windows.Controls.TextBlock]::new()
    $t.Text = $Text
    Set-WtStyle $t $Style
    $t
}

# 아이콘 글꼴(Segoe Fluent Icons / MDL2)의 글자 하나
function New-WtIcon([int]$Code) {
    $t = [System.Windows.Controls.TextBlock]::new()
    $t.Text = [string][char]$Code
    Set-WtStyle $t 'T.Icon'
    $t
}

function New-WtStack([ValidateSet('Vertical', 'Horizontal')][string]$Orientation = 'Vertical', [double]$Gap = 0) {
    $p = [System.Windows.Controls.StackPanel]::new()
    $p.Orientation = $Orientation
    $p.Tag = $Gap
    $p
}

# 쌓기 패널에 요소를 넣는다. 패널 Tag의 간격만큼 앞에 여백을 둔다.
function Add-WtChild($Panel, $Child) {
    $gap = if ($Panel.Tag -is [double]) { [double]$Panel.Tag } else { 0 }
    if ($Panel.Children.Count -gt 0 -and $gap -gt 0 -and $Child -is [System.Windows.FrameworkElement]) {
        $m = $Child.Margin
        if ($Panel.Orientation -eq 'Horizontal') {
            $Child.Margin = [System.Windows.Thickness]::new($m.Left + $gap, $m.Top, $m.Right, $m.Bottom)
        } else {
            $Child.Margin = [System.Windows.Thickness]::new($m.Left, $m.Top + $gap, $m.Right, $m.Bottom)
        }
    }
    [void]$Panel.Children.Add($Child)
    $Child
}

function New-WtCard {
    $b = [System.Windows.Controls.Border]::new()
    Set-WtStyle $b 'Card'
    $b
}

# 카드 머리: 제목(+ 개수) 왼쪽, 오른쪽에 링크 버튼 하나 (선택)
function New-WtCardHeader([string]$Title, [string]$Count, [string]$LinkText, [string]$LinkPage) {
    $g = [System.Windows.Controls.DockPanel]::new()
    $g.LastChildFill = $true
    $g.Margin = [System.Windows.Thickness]::new(0, 0, 0, 8)
    if ($LinkText) {
        $b = New-WtButton $LinkText -Kind Link
        $b.Tag = $LinkPage
        $b.Add_Click({ param($s, $e) Open-WtPage -Id $s.Tag })
        [System.Windows.Controls.DockPanel]::SetDock($b, 'Right')
        [void]$g.Children.Add($b)
    }
    # PowerShell 변수는 대소문자를 가리지 않는다: $title로 쓰면 [string]$Title에 들어가 글자로 바뀐다
    $head = New-WtText $Title 'T.H2'
    if ($Count) {
        $run = [System.Windows.Documents.Run]::new("  $Count")
        $run.FontWeight = 'Normal'
        $run.SetResourceReference([System.Windows.Documents.TextElement]::ForegroundProperty, 'B.SubText')
        $head.Inlines.Add($run)
    }
    $head.VerticalAlignment = 'Center'
    [void]$g.Children.Add($head)
    $g
}

# 탭 안 모듈(Register-WtPart)의 모듈 줄 하나: 아이콘 + 이름. 고른 줄은 선택 바탕 + 왼쪽 막대 (디자인 8절 업무)
function New-WtPartRow([string]$Title, [int]$Icon) {
    $row = [System.Windows.Controls.RadioButton]::new()
    Set-WtStyle $row 'Part.Row'
    $dock = [System.Windows.Controls.DockPanel]::new()
    $glyph = New-WtIcon $Icon
    Set-WtResource $glyph 'Foreground' 'B.Text.Secondary'
    $glyph.Margin = [System.Windows.Thickness]::new(0, 0, 12, 0)
    [System.Windows.Controls.DockPanel]::SetDock($glyph, 'Left')
    $label = New-WtText $Title 'T.Body'
    $label.TextWrapping = 'NoWrap'
    $label.TextTrimming = 'CharacterEllipsis'
    $label.VerticalAlignment = 'Center'
    foreach ($x in @($glyph, $label)) { [void]$dock.Children.Add($x) }
    $row.Content = $dock
    [System.Windows.Automation.AutomationProperties]::SetName($row, $Title)
    $row
}

# 모듈 목록의 맨 위 줄: 모듈 이름 + 개수(선택), 오른쪽에 단추들(선택, 준 순서대로 · 사이 4). 개수는 돌려준 Count.Text로 바꾼다
function New-WtPartListHead([string]$Title, [object[]]$Buttons = @(), [string]$Count = '') {
    $root = [System.Windows.Controls.DockPanel]::new()
    Set-WtStyle $root 'Part.ListHead'
    $label = New-WtText $Title 'T.H2'
    if ($Buttons.Count) {
        $side = New-WtStack Horizontal 4
        $side.VerticalAlignment = 'Center'
        foreach ($button in $Buttons) { $button.VerticalAlignment = 'Center'; [void](Add-WtChild $side $button) }
        [System.Windows.Controls.DockPanel]::SetDock($side, 'Right')
        [void]$root.Children.Add($side)
        $label.Margin = [System.Windows.Thickness]::new(0, 0, 8, 0)
    }
    $label.TextWrapping = 'NoWrap'
    $label.TextTrimming = 'CharacterEllipsis'
    $label.VerticalAlignment = 'Center'
    $run = [System.Windows.Documents.Run]::new($(if ($Count) { "  $Count" } else { '' }))
    $run.FontWeight = 'Normal'
    $run.SetResourceReference([System.Windows.Documents.TextElement]::ForegroundProperty, 'B.Text.Tertiary')
    $label.Inlines.Add($run)
    [void]$root.Children.Add($label)
    @{ Root = $root; Title = $label; Count = $run }
}

# 버튼. $Kind: Default · Primary · Danger · Icon · Link
function New-WtButton([string]$Text, [string]$Kind = 'Default', [int]$Icon = 0, [string]$ToolTip) {
    $b = [System.Windows.Controls.Button]::new()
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
        $label = [System.Windows.Controls.TextBlock]::new()
        $label.Text = $Text
        $label.VerticalAlignment = 'Center'
        [void](Add-WtChild $row $label)
        return $row
    }
    if ($Icon) { return New-WtIcon $Icon }
    $Text
}

# 나눔 버튼: 여러 개 중 하나를 고르는 버튼 묶음 (예: 미리보기 | 원문, 작게 | 보통 | 크게)
# $Options: @(@('값', '글'), ...). 고르면 & $OnChange '값'. $Group은 화면 안에서 겹치지 않는 이름
function New-WtSegmented([object[]]$Options, [string]$Selected, [string]$Group, [scriptblock]$OnChange) {
    $box = [System.Windows.Controls.Border]::new()
    Set-WtResource $box 'Background' 'B.Chip'
    Set-WtResource $box 'CornerRadius' 'F.Radius.Control'
    $box.Padding = [System.Windows.Thickness]::new(4)
    $box.HorizontalAlignment = 'Left'
    $row = New-WtStack Horizontal 4
    foreach ($o in $Options) {
        $rb = [System.Windows.Controls.RadioButton]::new()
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
    $g = [System.Windows.Controls.Grid]::new()
    $box = [System.Windows.Controls.TextBox]::new()
    Set-WtStyle $box 'Input'
    if ($Compact) { Set-WtResource $box 'MinHeight' 'F.Height.Compact'; Set-WtResource $box 'Height' 'F.Height.Compact' }
    $box.Padding = [System.Windows.Thickness]::new(32, 0, 10, 0)
    $icon = New-WtIcon 0xE721
    Set-WtResource $icon 'Foreground' 'B.Text.Tertiary'
    Set-WtResource $icon 'FontSize' 'F.Body'
    $icon.HorizontalAlignment = 'Left'
    $icon.Margin = [System.Windows.Thickness]::new(10, 0, 0, 0)
    $icon.IsHitTestVisible = $false
    $hintText = New-WtText $Hint 'T.Sub'   # $hint로 쓰면 [string]$Hint와 같은 변수가 된다
    $hintText.VerticalAlignment = 'Center'
    $hintText.Margin = [System.Windows.Thickness]::new(32, 0, 0, 0)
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

# ---- 찾기 · 바꾸기 막대 (메모 · 작업계획서) -----------------------------------------------------

# 위 줄: 찾기 칸 · Aa · .* · 개수 · 이전 · 다음 · 닫기, 아래 줄: 바꾸기 칸 · 바꾸기 · 모두 바꾸기. 처음에는 숨어 있다.
# 모양과 옵션 기억만 여기 있고 누르기 · 치기는 부르는 쪽이 붙인다. -Setting: 옵션을 기억할 설정의 앞 글(<앞 글>.case · .regex), -IdPrefix: 옵션 단추의 자동화 Id 앞 글
function New-WtFindBar([string]$Setting, [string]$IdPrefix) {
    $bar = [System.Windows.Controls.Border]::new()
    Set-WtStyle $bar 'Find.Bar'
    [System.Windows.Input.FocusManager]::SetIsFocusScope($bar, $true)
    $bar.Visibility = 'Collapsed'
    $rows = New-WtStack Vertical 8

    [System.Windows.Controls.Grid]::SetIsSharedSizeScope($rows, $true)
    $top = [System.Windows.Controls.Grid]::new()
    $top.ColumnDefinitions.Add([System.Windows.Controls.ColumnDefinition]::new())
    $actions = [System.Windows.Controls.ColumnDefinition]::new(); $actions.Width = 'Auto'; $actions.SharedSizeGroup = 'FindActions'
    $top.ColumnDefinitions.Add($actions)
    $optionsColumn = [System.Windows.Controls.ColumnDefinition]::new(); $optionsColumn.Width = 'Auto'
    $top.ColumnDefinitions.Insert(1, $optionsColumn)
    $options = New-WtStack Horizontal 4
    Set-WtStyle $options 'Find.Options'
    $options.VerticalAlignment = 'Center'
    # 여백까지 든 폭을 ActualWidth 의존 속성으로 알리는 칸. ColumnDefinition.ActualWidth는 변경 알림이 없다.
    $optionSlot = [System.Windows.Controls.Grid]::new()
    [System.Windows.Controls.Grid]::SetColumn($optionSlot, 1)
    [void]$optionSlot.Children.Add($options)
    [void]$top.Children.Add($optionSlot)
    $case = New-WtFindOption $Setting 'case' 'Aa' '대소문자 구분' "$IdPrefix-Case" 'Alt+C'
    $regex = New-WtFindOption $Setting 'regex' '.*' '정규식' "$IdPrefix-Regex" 'Alt+R'
    foreach ($option in $case, $regex) { [void](Add-WtChild $options $option) }
    $topActions = New-WtStack Horizontal
    # 두 줄의 단추 칸은 폭을 같이 쓴다(아래 줄이 더 넓다). 위 줄도 오른쪽에 붙여 닫기와 「모두 바꾸기」의 오른쪽 끝을 맞춘다(11-22 실사용 18)
    $topActions.HorizontalAlignment = 'Right'
    [System.Windows.Controls.Grid]::SetColumn($topActions, 2)
    [void]$top.Children.Add($topActions)
    $close = New-WtButton '' -Kind Icon -Icon 0xE711 -ToolTip '닫기 (Esc)'
    $next = New-WtButton '' -Kind Icon -Icon 0xE74B -ToolTip '다음 찾기 (Enter · F3)'
    $prev = New-WtButton '' -Kind Icon -Icon 0xE74A -ToolTip '이전 찾기 (Shift+Enter · Shift+F3)'
    $count = New-WtText '' 'T.Sub'
    $count.VerticalAlignment = 'Center'
    $count.Margin = [System.Windows.Thickness]::new(8, 0, 8, 0)
    foreach ($c in $count, $prev, $next, $close) { [void](Add-WtChild $topActions $c) }
    $sb = New-WtSearchBox '찾기'
    [void]$top.Children.Add($sb.Root)
    [void](Add-WtChild $rows $top)

    $low = [System.Windows.Controls.Grid]::new()
    $low.ColumnDefinitions.Add([System.Windows.Controls.ColumnDefinition]::new())
    $actions = [System.Windows.Controls.ColumnDefinition]::new(); $actions.Width = 'Auto'; $actions.SharedSizeGroup = 'FindActions'
    $low.ColumnDefinitions.Add($actions)
    $space = [System.Windows.Controls.ColumnDefinition]::new()
    $space.Width = [System.Windows.GridLength]::new(0)
    [void][System.Windows.Data.BindingOperations]::SetBinding($space, [System.Windows.Controls.ColumnDefinition]::WidthProperty,
        [System.Windows.Data.Binding]@{ Source = $optionSlot; Path = 'ActualWidth' })
    $low.ColumnDefinitions.Insert(1, $space)
    $lowActions = New-WtStack Horizontal
    [System.Windows.Controls.Grid]::SetColumn($lowActions, 2)
    [void]$low.Children.Add($lowActions)
    $all = New-WtButton '모두 바꾸기' -ToolTip '찾은 것을 모두 바꿉니다'
    $one = New-WtButton '바꾸기' -ToolTip '고른 곳을 바꾸고 다음을 찾습니다 (Enter)'
    $one.Margin = [System.Windows.Thickness]::new(8, 0, 0, 0)
    $all.Margin = [System.Windows.Thickness]::new(8, 0, 0, 0)
    foreach ($c in $one, $all) {
        [void](Add-WtChild $lowActions $c)
        [System.Windows.Controls.ToolTipService]::SetShowOnDisabled($c, $true)
    }
    $replaceRoot = [System.Windows.Controls.Grid]::new()
    $rep = [System.Windows.Controls.TextBox]::new()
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
    $validation = [System.Windows.Data.Binding]::new('Value')
    $validation.Source = [pscustomobject]@{ Value = '' }
    $find = @{ Bar = $bar; Rows = $rows; Query = $sb.Box; QueryRoot = $sb.Root; Count = $count; ReplaceRow = $low; Replace = $rep; ReplaceRoot = $replaceRoot
        Case = $case; Regex = $regex; Prev = $prev; Next = $next; Close = $close; One = $one; All = $all; Error = ''
        Total = 0; ReplaceTips = @($one.ToolTip, $all.ToolTip)
        Validation = $sb.Box.SetBinding([System.Windows.FrameworkElement]::UidProperty, $validation) }
    Update-WtFindBarButtons $find
    $find
}

function New-WtFindOption([string]$Setting, [string]$Option, [string]$Text, [string]$Name, [string]$Id, [string]$Key) {
    $button = [System.Windows.Controls.Primitives.ToggleButton]::new()
    Set-WtStyle $button 'Find.Option'
    $button.Content = $Text; $button.ToolTip = "$Name ($Key)"
    [System.Windows.Automation.AutomationProperties]::SetAutomationId($button, $Id)
    [System.Windows.Automation.AutomationProperties]::SetName($button, $Name)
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
        [System.Windows.Controls.Validation]::MarkInvalid($Find.Validation,
            [System.Windows.Controls.ValidationError]::new([System.Windows.Controls.ExceptionValidationRule]::new(), $Find.Validation, $Reason, $null))
        $Find.Query.Padding = [System.Windows.Thickness]::new(32, 0, 32, 0)
        $Find.Count.Text = '식 오류'
        $Find.Count.ToolTip = $Reason
    } else {
        [System.Windows.Controls.Validation]::ClearInvalid($Find.Validation)
        $Find.Query.Padding = [System.Windows.Thickness]::new(32, 0, 10, 0)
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
function Get-WtFindProblem([System.Exception]$Problem) {
    while ($Problem.InnerException) { $Problem = $Problem.InnerException }
    if ($Problem -is [System.Text.RegularExpressions.RegexMatchTimeoutException]) { return '식이 너무 오래 걸립니다. 식을 좁히세요.' }
    if ($Problem -isnot [System.Text.RegularExpressions.RegexParseException]) { return }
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
    $sb = [System.Text.StringBuilder]::new()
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
    if ($Modifiers -ne [System.Windows.Input.ModifierKeys]::Alt -or -not $Find.Bar.IsKeyboardFocusWithin) { return $false }
    $button = switch ([string]$Key) { 'C' { $Find.Case }; 'R' { $Find.Regex } }
    if (-not $button) { return $false }
    $button.IsChecked = -not $button.IsChecked
    $true
}
Export-ModuleMember -Function New-WtFindBar, Set-WtFindBarError, Update-WtFindBarButtons, Get-WtFindProblem, ConvertTo-WtRegexReplacement, Invoke-WtFindOptionKey

# 작은 칩 표시. $Bg/$Fg는 테마 리소스 이름 (예: 'Att.WorkBg', 'Att.Work')
function New-WtTag([string]$Text, [string]$Bg = 'Bg.Selected', [string]$Fg = 'Accent.Text', [int]$Icon = 0) {
    $b = [System.Windows.Controls.Border]::new()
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

# 조건 칩: 텍스트 + 오른쪽 20×24 삭제 영역. 호출자는 Remove.Click에 해제 동작을 붙인다.
function New-WtFilterChip([string]$Text) {
    $root = [System.Windows.Controls.Border]::new()
    Set-WtStyle $root 'Chip.Filter'
    $layers = [System.Windows.Controls.Grid]::new()
    $outline = [System.Windows.Controls.Border]::new()
    Set-WtResource $outline 'CornerRadius' 'F.Radius.Control'
    Set-WtResource $outline 'BorderBrush' 'B.Border.Default'
    $outline.BorderThickness = [System.Windows.Thickness]::new(1)
    $outline.IsHitTestVisible = $false
    [void]$layers.Children.Add($outline)
    $row = New-WtStack Horizontal 4
    $row.Margin = [System.Windows.Thickness]::new(8, 0, 0, 0)
    $label = New-WtText $Text 'T.Sub'
    Set-WtResource $label 'Foreground' 'B.Text.Primary'
    $label.VerticalAlignment = 'Center'
    $label.TextWrapping = 'NoWrap'
    [void](Add-WtChild $row $label)
    $remove = [System.Windows.Controls.Button]::new()
    Set-WtStyle $remove 'Chip.Remove'
    $remove.ToolTip = $Text
    [System.Windows.Automation.AutomationProperties]::SetName($remove, $Text)
    [void](Add-WtChild $row $remove)
    [void]$layers.Children.Add($row)
    $root.Child = $layers
    @{ Root = $root; Remove = $remove }
}

# 화면 맨 위: 작은 설명(선택) + 큰 제목 + 오른쪽 요소(선택)
function New-WtPageHeader([string]$Title, [string]$Sub, $Right) {
    $d = [System.Windows.Controls.DockPanel]::new()
    $d.Margin = [System.Windows.Thickness]::new(8, 12, 8, 12)
    if ($Right) {
        [System.Windows.Controls.DockPanel]::SetDock($Right, 'Right')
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
        $dock = [System.Windows.Controls.DockPanel]::new()
        $dock.LastChildFill = $true
        return @{ Root = $dock; Panel = $dock }
    }
    $sv = [System.Windows.Controls.ScrollViewer]::new()
    $sv.VerticalScrollBarVisibility = 'Auto'
    $sv.HorizontalScrollBarVisibility = 'Disabled'
    $sv.Focusable = $false
    $panel = New-WtStack Vertical 8
    $sv.Content = $panel
    @{ Root = $sv; Panel = $panel }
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

$script:ko = [System.Globalization.CultureInfo]::GetCultureInfo('ko-KR')

# 날짜를 한국어로. 예: Format-WtDate (Get-Date) 'M월 d일 dddd' → 10월 22일 목요일
function Format-WtDate([datetime]$Date, [string]$Format) { $Date.ToString($Format, $script:ko) }

function Show-WtMessage([string]$Text, [string]$Title = 'WorkTool', [string]$Icon = 'Information') {
    [void][System.Windows.MessageBox]::Show($Text, $Title, 'OK', $Icon)
}

function Confirm-WtYesNo([string]$Text, [string]$Title = 'WorkTool') {
    [System.Windows.MessageBox]::Show($Text, $Title, 'YesNo', 'Question') -eq 'Yes'
}

# 오류를 사용자에게 보여 준다. 문구는 그대로 복사해서 알려 줄 수 있게 한다.
function Show-WtError($ErrorRecord, [string]$Where = '') {
    $msg = if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) {
        $pos = if ($ErrorRecord.InvocationInfo) { $ErrorRecord.InvocationInfo.PositionMessage } else { '' }
        "$($ErrorRecord.Exception.Message)`n`n위치: $pos"
    } elseif ($ErrorRecord -is [System.Exception]) {
        "$($ErrorRecord.Message)`n`n$($ErrorRecord.StackTrace)"
    } else { [string]$ErrorRecord }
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
    $styles = Get-WtStyleDictionary
    $grid.Columns[0].CellStyle = $styles['Task.CheckCell']
    foreach ($column in @($grid.Columns)[1..4]) { $column.ElementStyle = $styles['Task.RowText'] }
    # 그룹 행의 ItemsPresenter가 무한 폭으로 측정돼도 이름 열이 남는 폭을 채운다.
    $grid.Add_SizeChanged({ param($s, $e) $s.Columns[1].Width = [System.Windows.Controls.DataGridLength]::new([Math]::Max(200, $s.ActualWidth - 60 - 72 - 72 - 200 - 24)) })
    $grid
}

# 카드 한 장을 채우는 화면. 머리줄 · 표 · 아래 줄의 여백은 Card.Head · Card.Body · Card.Foot으로 준다
function New-WtTaskPage {
    $page = New-WtPage -Fill
    $card = New-WtCard
    Set-WtStyle $card 'Panel.Surface'
    $inner = [System.Windows.Controls.DockPanel]::new()
    $card.Child = $inner
    [void]$page.Panel.Children.Add($card)
    @{ Root = $page.Root; Panel = $inner }
}

# 대화상자 모양은 여기에서만 정한다. 호출자는 본문/버튼과 처리기만 붙인다.
# -Title은 본문 큰 제목이다. 창 제목줄은 Windows 메시지 상자처럼 앱 이름만 써서 같은 글이 두 번 보이지 않게 한다(값 문서 7절 대화상자)
function New-WtModal([string]$Title) {
    $w = [System.Windows.Window]::new()
    $w.Title = 'WorkTool'; $w.Width = 480; $w.SizeToContent = 'Height'; $w.ResizeMode = 'NoResize'
    $w.WindowStyle = 'ToolWindow'; $w.ShowInTaskbar = $false; $w.WindowStartupLocation = 'CenterOwner'
    $owner = Get-WtWindow
    if ($owner -and $owner.IsVisible) { $w.Owner = $owner; $w.Resources.MergedDictionaries.Add($owner.Resources) }
    else { $w.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary)) }
    Set-WtResource $w Background 'B.Card'; Set-WtResource $w Foreground 'B.Text'; Set-WtResource $w FontFamily 'Font.UI'
    $body = New-WtStack Vertical 12; $body.Margin = [System.Windows.Thickness]::new(24)
    $heading = New-WtText $Title 'T.Dialog'
    [void](Add-WtChild $body $heading)
    $content = New-WtStack Vertical 8; [void](Add-WtChild $body $content)
    $errorText = New-WtText '' 'T.Sub'; Set-WtResource $errorText Foreground 'B.Danger'
    $errorText.Visibility = 'Collapsed'; [void](Add-WtChild $body $errorText)
    $buttons = New-WtStack Horizontal 8; $buttons.HorizontalAlignment = 'Right'
    $buttons.Margin = [System.Windows.Thickness]::new(0, 12, 0, 0); [void](Add-WtChild $body $buttons)
    $w.Content = $body
    @{ Window = $w; Body = $content; Error = $errorText; Buttons = $buttons }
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
    $box = [System.Windows.Controls.TextBox]::new()
    Set-WtStyle $box 'Input'
    if ($Text) { $box.Text = $Text }
    [System.Windows.Automation.AutomationProperties]::SetName($box, $Label)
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
    if ($Box -isnot [System.Windows.Controls.TextBox]) { return }
    $expression = $Box.GetBindingExpression([System.Windows.Controls.TextBox]::TextProperty)
    if (-not $expression) { $expression = $Box.GetBindingExpression([System.Windows.FrameworkElement]::UidProperty) }
    if (-not $expression) {
        if (-not $Message) { return }
        $binding = [System.Windows.Data.Binding]::new('Value'); $binding.Source = [pscustomobject]@{ Value = '' }
        $expression = $Box.SetBinding([System.Windows.FrameworkElement]::UidProperty, $binding)
    }
    if ($Message) {
        [System.Windows.Controls.Validation]::MarkInvalid($expression,
            [System.Windows.Controls.ValidationError]::new([System.Windows.Controls.ExceptionValidationRule]::new(), $expression, $Message, $null))
    } else { [System.Windows.Controls.Validation]::ClearInvalid($expression) }
}

# 편집 폼 칸들의 지금 값(글 칸 · 고르기 칸 · 체크 상자 · 체크 상자 묶음)을 한 글로. 열 때 값과 비교해 고친 것이 있는지 본다
# (고친 폼을 떠날 때 Read-WtSaveChoice로 물을지). $Fields = @{ 이름 = 칸 }
function Get-WtFormState([hashtable]$Fields) {
    @(foreach ($key in @($Fields.Keys | Sort-Object)) {
            $c = $Fields[$key]
            $value = if ($c -is [System.Windows.Controls.TextBox]) { $c.Text }
            elseif ($c -is [System.Windows.Controls.ComboBox]) { [string]$c.SelectedItem }
            elseif ($c -is [System.Windows.Controls.Primitives.ToggleButton]) { [string]$c.IsChecked }
            elseif ($c -is [System.Windows.Controls.Panel]) { @($c.Children | Where-Object { $_ -is [System.Windows.Controls.CheckBox] -and $_.IsChecked } | ForEach-Object { [string]$_.Tag }) -join ',' }
            else { '' }
            "$key=$value"
        }) -join "`n"
}

# ---- 입력 칸 공통 동작 (11-24 실사용 보고: Tab 선택 · 시각 모양 · 폼 저장 키 · 틀린 칸 포커스) ----------------------------

# 지금 누른 보조 키. 검사는 이 함수를 바꿔 끼워 실제 키보드 없이 Ctrl 등을 준다(메모의 Get-WtMemoModifiers와 같음)
function Get-WtKeyModifiers { [System.Windows.Input.Keyboard]::Modifiers }

# 포커스가 Tab · Shift+Tab(키보드 이동)으로 옮겨지는 중인지. Ctrl+Tab은 탭 전환이라 뺀다. 검사가 바꿔 끼운다
function Test-WtTabNavigation {
    [System.Windows.Input.Keyboard]::IsKeyDown([System.Windows.Input.Key]::Tab) -and
        -not ((Get-WtKeyModifiers) -band [System.Windows.Input.ModifierKeys]::Control)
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
$script:formSaveKeys = [System.Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()
function Register-WtFormSaveKeys($Form, [scriptblock]$OnSave) {
    $script:formSaveKeys.AddOrUpdate($Form, $OnSave)
    $Form.Add_KeyDown({ param($s, $e) Invoke-WtFormSaveKey $s $e })
}
function Invoke-WtFormSaveKey($Form, $KeyEvent) {
    $save = $null
    if ($KeyEvent.Handled -or -not $script:formSaveKeys.TryGetValue($Form, [ref]$save)) { return }
    $mods = Get-WtKeyModifiers
    $source = $KeyEvent.OriginalSource
    $enter = $KeyEvent.Key -eq [System.Windows.Input.Key]::Return -and $mods -eq [System.Windows.Input.ModifierKeys]::None -and
        $source -is [System.Windows.Controls.TextBox] -and -not $source.AcceptsReturn -and -not $source.IsReadOnly
    $ctrlS = $KeyEvent.Key -eq [System.Windows.Input.Key]::S -and $mods -eq [System.Windows.Input.ModifierKeys]::Control
    if (-not $enter -and -not $ctrlS) { return }
    $KeyEvent.Handled = $true
    & $save
}

# 저장했는데 칸 오류가 나면 틀린 칸으로 포커스를 옮긴다. 글 칸은 글 전체를 골라 바로 다시 치게 한다(Windows 대화 상자의 값 검사 실패와 같음).
# 칸 묶음(요일 체크 상자 줄 등)은 첫 칸으로. 표에서 칸을 눌러 편집 폼의 그 칸으로 갈 때도 쓴다. 옮겼으면 $true
function Set-WtInputFocus($Control) {
    if ($Control -is [System.Windows.Controls.Panel]) {
        $Control = @($Control.Children | Where-Object { $_ -is [System.Windows.UIElement] -and $_.Focusable -and $_.IsEnabled -and $_.IsVisible })[0]
    }
    if ($Control -isnot [System.Windows.UIElement] -or -not $Control.IsEnabled -or -not $Control.IsVisible) { return $false }
    [void]$Control.Focus()
    if ($Control -is [System.Windows.Controls.TextBox]) { $Control.SelectAll() }
    $Control.IsKeyboardFocusWithin
}

function New-WtMinuteInput([int]$Value) {
    $row = New-WtStack Horizontal 12
    $box = [System.Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input'
    $box.Width = 160; $box.Text = [string]$Value
    [System.Windows.Automation.AutomationProperties]::SetName($box, '새로 고침 간격 (분)')
    [void](Add-WtChild $row $box)
    $unit = New-WtText '분'; $unit.VerticalAlignment = 'Center'; [void](Add-WtChild $row $unit)
    @{ Root = $row; Box = $box }
}

function New-WtPollTimer([scriptblock]$Tick) {
    $timer = [System.Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromMilliseconds(250)
    $timer.Add_Tick($Tick)
    $timer
}

function Get-WtUiWorkBudget { @{ Milliseconds = 16; Items = 32 } }

# PageUp → -1, PageDown → 1, 나머지 → 0. 키 이름 글자로 비교하지 않는다:
# WPF에서 PageDown은 Next와 같은 값이라 글자로 바꾸면 'Next'가 나와 'PageDown'과 맞지 않는다(PageUp도 Prior와 같은 값)
function Get-WtPageStep($Key) {
    if ($Key -eq [System.Windows.Input.Key]::PageUp) { return -1 }
    if ($Key -eq [System.Windows.Input.Key]::PageDown) { return 1 }
    0
}

# 해 · 달 고르기. $Popup은 화면 XAML 안에 둔 Popup이다(그래야 창의 테마 자원을 물려받는다).
# OnPick { param([datetime]$Month) }는 고른 달의 1일을 받는다. 보고 있는 달은 강조색이다.
# 키: Esc 닫기, PageUp · PageDown 해 이동, Tab · 화살표로 달 칸 이동, Enter · Space 고르기
function New-WtMonthPicker($Popup, [scriptblock]$OnPick, [scriptblock]$OnToday) {
    $picker = @{ Popup = $Popup; OnPick = $OnPick; OnToday = $OnToday; Year = [datetime]::Today.Year; Current = [datetime]::Today; Buttons = [System.Collections.Generic.List[object]]::new(); YearText = $null }
    $panel = [System.Windows.Controls.Border]::new(); Set-WtStyle $panel 'Picker.Panel'; $panel.Tag = $picker
    $col = New-WtStack
    $head = [System.Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Picker.Head'
    foreach ($step in -1, 1) {
        $tip = if ($step -lt 0) { '이전 해 (PageUp)' } else { '다음 해 (PageDown)' }
        $b = New-WtButton '' -Kind Icon -Icon $(if ($step -lt 0) { 0xE76B } else { 0xE76C }) -ToolTip $tip
        [System.Windows.Automation.AutomationProperties]::SetName($b, $tip)
        $b.Tag = @{ Picker = $picker; Step = $step }
        $b.Add_Click({ param($s, $e) $s.Tag.Picker.Year += $s.Tag.Step; Update-WtMonthPicker $s.Tag.Picker })
        [System.Windows.Controls.DockPanel]::SetDock($b, $(if ($step -lt 0) { 'Left' } else { 'Right' }))
        [void]$head.Children.Add($b)
    }
    $picker.YearText = New-WtText '' 'Picker.Year'; [void]$head.Children.Add($picker.YearText)
    $grid = [System.Windows.Controls.Primitives.UniformGrid]::new(); $grid.Columns = 4
    for ($m = 1; $m -le 12; $m++) {
        $b = [System.Windows.Controls.Button]::new(); $b.Content = "${m}월"; $b.Tag = @{ Picker = $picker; Month = $m }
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
    if ($Key -eq [System.Windows.Input.Key]::Escape) { $Picker.Popup.IsOpen = $false; return $true }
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
        [System.Windows.Automation.AutomationProperties]::SetName($b, "$($Picker.Year)년 $($i + 1)월")
    }
}
# 보고 있는 달($Current)로 맞춰 연다. 그 달 칸에 포커스를 둔다
function Open-WtMonthPicker($Picker, [datetime]$Current) {
    $Picker.Current = $Current; $Picker.Year = $Current.Year
    Update-WtMonthPicker $Picker
    $Picker.Popup.IsOpen = $true
    $target = $Picker.Buttons[$Current.Month - 1]
    [void]$target.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Input, [Action]({ [void]$target.Focus() }.GetNewClosure()))
}

function New-WtContextMenu {
    $menu = [System.Windows.Controls.ContextMenu]::new()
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
    $item = [System.Windows.Controls.MenuItem]::new()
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
    $item = [System.Windows.Controls.MenuItem]::new()
    $item.Header = $Text
    Set-WtStyle $item 'Home.PinSubmenuItem'
    if ($Icon) { $item.Icon = New-WtMenuIcon $Icon }
    if ($Fill) {
        $item.Tag = @{ Fill = $Fill; Value = $Value }
        [void]$item.Items.Add([System.Windows.Controls.MenuItem]::new())   # 항목이 하나는 있어야 펼칠 수 있다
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
        $script:rightBelowPlacement = [System.Windows.Controls.Primitives.CustomPopupPlacementCallback]{
            param([System.Windows.Size]$PopupSize, [System.Windows.Size]$TargetSize, [System.Windows.Point]$Offset)
            , [System.Windows.Controls.Primitives.CustomPopupPlacement[]]@(
                [System.Windows.Controls.Primitives.CustomPopupPlacement]::new([System.Windows.Point]::new($TargetSize.Width - $PopupSize.Width, $TargetSize.Height), 'Horizontal'))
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
    $menuType = [System.Windows.Controls.ContextMenu]
    [System.Windows.EventManager]::RegisterClassHandler($menuType, $menuType::OpenedEvent, [System.Windows.RoutedEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtMenuGuard')) 'open' $s $e })
    [System.Windows.EventManager]::RegisterClassHandler($menuType, $menuType::ClosedEvent, [System.Windows.RoutedEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtMenuGuard')) 'close' $s $e })
    [System.Windows.EventManager]::RegisterClassHandler($menuType, [System.Windows.Input.Mouse]::PreviewMouseDownOutsideCapturedElementEvent, [System.Windows.Input.MouseButtonEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtMenuGuard')) 'press' $s $e })
    [System.Windows.EventManager]::RegisterClassHandler([System.Windows.Controls.MenuItem], [System.Windows.Controls.MenuItem]::SubmenuOpenedEvent, [System.Windows.RoutedEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtMenuGuard')) 'sub' $s $e })
}
function Invoke-WtMenuGuard([string]$What, $Source, $EventInfo) {
    $byKeyboard = [System.Windows.Input.InputManager]::Current.MostRecentInputDevice -is [System.Windows.Input.KeyboardDevice]
    switch ($What) {
        'open' {
            # 메뉴 안쪽만 막는다. 메뉴 자신은 마우스를 잡고 있어, 막으면 WPF가 잡기를 놓고 메뉴를 바로 닫는다
            Stop-WtMenuGuard
            if (-not $byKeyboard) { return }
            [void]$Source.ApplyTemplate()
            if ([System.Windows.Media.VisualTreeHelper]::GetChildrenCount($Source)) { Add-WtMenuGuard $Source ([System.Windows.Media.VisualTreeHelper]::GetChild($Source, 0)) }
        }
        'close' { if ($script:menuGuard -and [object]::ReferenceEquals($script:menuGuard.Menu, $Source)) { Stop-WtMenuGuard } }
        'sub' {
            if (-not $byKeyboard -or -not [object]::ReferenceEquals($Source, $EventInfo.OriginalSource)) { return }
            $owner = $Source
            while ($owner -and $owner -isnot [System.Windows.Controls.ContextMenu]) { $owner = [System.Windows.LogicalTreeHelper]::GetParent($owner) }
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
        $timer = [System.Windows.Threading.DispatcherTimer]::new()
        $timer.Interval = [TimeSpan]::FromMilliseconds(40)
        $timer.Add_Tick({ Step-WtMenuGuard })
        $script:menuGuard = @{ Menu = $Menu; Parts = [System.Collections.Generic.List[object]]::new(); At = (Get-WtPointerPosition); Timer = $timer }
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
    foreach ($part in $guard.Parts) { $part.ClearValue([System.Windows.UIElement]::IsHitTestVisibleProperty) }
}
# 화면에서의 마우스 자리(요소 기준이면 스크롤 · 펼침 애니메이션에도 바뀐다) · 요소가 마우스 아래인지. 검사는 이 둘을 바꿔 끼운다
function Get-WtPointerPosition { [System.Windows.Forms.Control]::MousePosition }
function Test-WtPointerOver($Element) {
    $at = [System.Windows.Input.Mouse]::GetPosition($Element)
    $at.X -ge 0 -and $at.Y -ge 0 -and $at.X -lt $Element.ActualWidth -and $at.Y -lt $Element.ActualHeight
}

# 메뉴 안의 묶음 이름(누를 수 없는 줄)
function New-WtMenuCaption([string]$Text) {
    $item = [System.Windows.Controls.MenuItem]::new()
    $item.Header = $Text; $item.IsEnabled = $false
    $item
}

function Get-WtVisualChild($Root, [type]$Type) {
    if ($Root -is $Type) { return $Root }
    for ($i = 0; $i -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($Root); $i++) {
        $found = Get-WtVisualChild ([System.Windows.Media.VisualTreeHelper]::GetChild($Root, $i)) $Type
        if ($found) { return $found }
    }
    $null
}

Export-ModuleMember -Function New-WtMonthPicker, Update-WtMonthPicker, Open-WtMonthPicker, Invoke-WtMonthPickerKey, Get-WtPageStep
Export-ModuleMember -Function Get-WtUiWorkBudget, New-WtPollTimer, New-WtTaskGrid, New-WtTaskPage, New-WtModal, Read-WtName, Read-WtSaveChoice, Set-WtInputError, Get-WtFormState, New-WtMinuteInput, New-WtContextMenu, New-WtMenuItem, New-WtMenuIcon, New-WtSubmenuItem, New-WtMenuCaption,
    Get-WtKeyModifiers, Register-WtTimeInput, Update-WtTimeInput, Register-WtFormSaveKeys, Set-WtInputFocus,
    Set-WtButtonMenuPlacement, Open-WtButtonMenu, Get-WtVisualChild,
    Get-WtStyleDictionary, Add-WtViewStyles, ConvertFrom-WtXaml, Get-WtNamedElements, Set-WtStyle, Set-WtResource,
    New-WtText, New-WtIcon, New-WtStack, Add-WtChild, New-WtCard, New-WtCardHeader, New-WtButton, New-WtButtonContent, New-WtSegmented, New-WtSearchBox, New-WtTag, New-WtFilterChip,
    New-WtPageHeader, New-WtPage, New-WtEmptyState, Format-WtDate, Show-WtMessage, Confirm-WtYesNo, Show-WtError

# 상태에 따른 치수·배치만 바꾼다. 저장·단축키 판단은 Shell이 한다.
function Set-WtNavBadge($Item, [bool]$Visible) {
    $Item.IconDot.Visibility = if ($Visible) { 'Visible' } else { 'Collapsed' }
    Set-WtResource $Item.IconDot Fill $(if ($Item.Addon.BadgeKind -eq 'active') { 'B.Accent' } else { 'B.Status.Warning.Icon' })
}

function New-WtNavSeparator {
    $line = [System.Windows.Controls.Border]::new()
    Set-WtStyle $line 'Shell.NavSeparator'
    $line
}

function New-WtStatusButton([string]$Text, [int]$Icon = 0) {
    $button = [System.Windows.Controls.Button]::new()
    Set-WtStyle $button 'Btn.Status'
    $row = (Get-WtStyleDictionary)['Shell.StatusItem'].LoadContent()
    $row.FindName('Text').Text = $Text
    $row.FindName('Icon').Text = if ($Icon) { [string][char]$Icon } else { '' }
    $row.FindName('Icon').Visibility = if ($Icon) { 'Visible' } else { 'Collapsed' }
    $button.Content = $row
    $button
}

# 오른쪽은 원래 폭을 유지한다. 왼쪽은 뒤에서부터 폭을 확보해 앞 항목부터 줄인다.
function Set-WtStatusLayout($Panel) {
    $remaining = $Panel.ActualWidth
    for ($i = $Panel.Children.Count - 1; $i -ge 0; $i--) {
        $button = $Panel.Children[$i]
        $button.MaxWidth = [double]::PositiveInfinity
        $button.Measure([System.Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity))
        $naturalWidth = $button.DesiredSize.Width
        $width = [math]::Min($remaining, $naturalWidth)
        # 남는 폭이 충분하면 원래 측정·배치에 맡긴다. 자연 폭으로 다시 제한하면 배치 반올림으로 끝 글자가 잘린다.
        if ($naturalWidth -gt $remaining) { $button.MaxWidth = [math]::Max(0, $width) }
        $remaining = [math]::Max(0, $remaining - $width)
    }
}
function Set-WtSidePanelLayout($Panel, [bool]$Collapsed, [bool]$Narrow) {
    $railWidth = (Get-WtStyleDictionary)['F.SidePanel.RailWidth']
    $Panel.Root.Width = if ($Collapsed -or $Narrow) { $railWidth } else { $Panel.Width }
    $Panel.Root.HorizontalAlignment = $Panel.Side
    $Panel.Expanded.Width = $Panel.Width
    $Panel.Expanded.HorizontalAlignment = $Panel.Side
    $Panel.Rail.HorizontalAlignment = $Panel.Side
    $Panel.Expanded.Visibility = if ($Collapsed) { 'Collapsed' } else { 'Visible' }
    $Panel.Rail.Visibility = if ($Collapsed) { 'Visible' } else { 'Collapsed' }
    # 카드 사이는 간격으로 나눈다. 내용 위에 겹칠 때만 선으로 경계를 보인다.
    $gap = (Get-WtStyleDictionary)['F.SidePanel.Gap']
    $Panel.Root.Margin = if ($Panel.Side -eq 'Right') { [System.Windows.Thickness]::new($gap, 0, 0, 0) } else { [System.Windows.Thickness]::new(0, 0, $gap, 0) }
    $Panel.Expanded.BorderThickness = [System.Windows.Thickness]::new($(if ($Narrow -and -not $Collapsed) { 1 } else { 0 }))
    # 겹칠 때 카드는 레일 자리보다 넓다. 넘치는 만큼 왼쪽 여백을 빼지 않으면 WPF가 레일 폭으로 잘라 그린다
    $Panel.Expanded.Margin = [System.Windows.Thickness]::new($(if ($Narrow -and -not $Collapsed) { $railWidth - $Panel.Width } else { 0 }), 0, 0, 0)
    [System.Windows.Controls.DockPanel]::SetDock($Panel.Collapse, $(if ($Panel.Side -eq 'Right') { 'Left' } else { 'Right' }))
    $Panel.CollapseGlyph.Text = [string][char]$(if ($Panel.Side -eq 'Right') { 0xE76C } else { 0xE76B })
    $Panel.OpenGlyph.Text = [string][char]$(if ($Panel.Side -eq 'Right') { 0xE76B } else { 0xE76C })
}

Export-ModuleMember -Function Get-WtShellXaml, Set-WtNavBadge, New-WtNavSeparator, New-WtStatusButton, Set-WtStatusLayout, Set-WtSidePanelLayout

# 메뉴 툴팁은 항목 오른쪽에 두고, 내용 높이가 달라져도 항목과 세로 가운데를 맞춘다.
function Set-WtNavToolTip($Button, [string]$Text) {
    [System.Windows.Controls.ToolTipService]::SetPlacement($Button, [System.Windows.Controls.Primitives.PlacementMode]::Right)
    if ($Button.ToolTip -isnot [System.Windows.Controls.ToolTip]) {
        $tip = [System.Windows.Controls.ToolTip]::new()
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
    $header.ClearValue([System.Windows.FrameworkElement]::MarginProperty)
    Set-WtStyle $header 'Utility.PageHeader'
    $header
}
Export-ModuleMember -Function New-WtUtilityPageHeader

# 홈 전용 배치 · 공통 부품. 값은 디자인 3판 7·8절.
# 내용이 창보다 작으면 마지막 카드가 남은 높이를 채우고, 크면 화면 전체가 스크롤된다.
function New-WtHomeLayout {
    $scroll = [System.Windows.Controls.ScrollViewer]::new()
    $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'; $scroll.Focusable = $false
    $root = [System.Windows.Controls.DockPanel]::new()
    $viewport = [System.Windows.Data.Binding]::new('ViewportHeight'); $viewport.Source = $scroll
    [void]$root.SetBinding([System.Windows.FrameworkElement]::MinHeightProperty, $viewport)
    $headArea = New-WtStack Vertical; Set-WtStyle $headArea 'Home.Head'
    $title = New-WtText '' 'T.Display'; [void]$headArea.Children.Add($title)
    $head = New-WtStack Vertical; [void]$headArea.Children.Add($head)
    [System.Windows.Controls.DockPanel]::SetDock($headArea, 'Top'); [void]$root.Children.Add($headArea)
    $grid = [System.Windows.Controls.Grid]::new()
    foreach ($width in @([System.Windows.GridLength]::new(1, 'Star'), [System.Windows.GridLength]::new(8), [System.Windows.GridLength]::new(320))) {
        $column = [System.Windows.Controls.ColumnDefinition]::new(); $column.Width = $width; $grid.ColumnDefinitions.Add($column)
    }
    $main = [System.Windows.Controls.DockPanel]::new(); $main.Tag = [double]8
    $side = [System.Windows.Controls.DockPanel]::new(); $side.Tag = [double]8
    [System.Windows.Controls.Grid]::SetColumn($side, 2)
    [void]$grid.Children.Add($main); [void]$grid.Children.Add($side); [void]$root.Children.Add($grid)
    $scroll.Content = $root
    @{ Root = $scroll; Title = $title; Head = $head; Main = $main; Side = $side }
}

function New-WtHomePinMenuItem($Shortcut, [scriptblock]$OnChange) {
    $menuItem = [System.Windows.Controls.MenuItem]::new()
    $menuItem.Header = if (Test-WtHomePin -Page $Shortcut.Page -Key $Shortcut.Key) { '홈 고정 해제' } else { '홈에 고정' }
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
    $button = [System.Windows.Controls.Button]::new(); Set-WtStyle $button 'Home.Tile'
    $button.Tag = $Shortcut; $button.ToolTip = $Shortcut.Title
    [System.Windows.Automation.AutomationProperties]::SetName($button, $Shortcut.Title)
    $row = [System.Windows.Controls.DockPanel]::new()
    $icon = New-WtIcon ([int]$Shortcut.Icon); $icon.Width = 16; $icon.Height = 16; $icon.Margin = [System.Windows.Thickness]::new(0, 0, 12, 0)
    Set-WtResource $icon Foreground 'B.Text.Secondary'
    [System.Windows.Controls.DockPanel]::SetDock($icon, 'Left'); [void]$row.Children.Add($icon)
    $texts = New-WtStack Vertical; $texts.VerticalAlignment = 'Center'
    $titleText = New-WtText $Shortcut.Title; $titleText.TextWrapping = 'NoWrap'; $titleText.TextTrimming = 'CharacterEllipsis'
    $subText = New-WtText $Shortcut.Sub 'T.CaptionMuted'; $subText.TextWrapping = 'NoWrap'; $subText.TextTrimming = 'CharacterEllipsis'
    [void]$texts.Children.Add($titleText); [void]$texts.Children.Add($subText); [void]$row.Children.Add($texts)
    $button.Content = $row
    $button.Add_Click({ param($s, $e) Open-WtPage -Id $s.Tag.Page -Args @{ Key = $s.Tag.Key } })
    $button.ContextMenu = New-WtHomePinContextMenu
    $button.ContextMenu.Tag = $OnChange
    [void]$button.ContextMenu.Items.Add((New-WtHomePinMenuItem $Shortcut -OnChange $OnChange))
    $button.Add_ContextMenuOpening({
            param($s, $e)
            $s.ContextMenu.Items.Clear()
            [void]$s.ContextMenu.Items.Add((New-WtHomePinMenuItem $s.Tag -OnChange $s.ContextMenu.Tag))
        })
    $button
}

function New-WtShortcutCard([object[]]$Items, [scriptblock]$OnChange) {
    $card = New-WtCard; Set-WtStyle $card 'Home.Card'
    $panel = New-WtStack Vertical 4
    [void](Add-WtChild $panel (New-WtText '바로 가기' 'T.H2'))
    $card.Child = $panel
    if (-not $Items.Count) { [void](Add-WtChild $panel (New-WtText '자주 연 항목이 여기에 표시됩니다' 'T.Sub')); return $card }
    $grid = [System.Windows.Controls.Grid]::new()
    foreach ($width in @([System.Windows.GridLength]::new(1, 'Star'), [System.Windows.GridLength]::new(32), [System.Windows.GridLength]::new(1, 'Star'))) {
        $cd = [System.Windows.Controls.ColumnDefinition]::new(); $cd.Width = $width; $grid.ColumnDefinitions.Add($cd)
    }
    for ($i = 0; $i -lt [Math]::Min(8, $Items.Count); $i++) {
        $rowIndex = [int][Math]::Floor($i / 2)
        if ($i % 2 -eq 0) { $rd = [System.Windows.Controls.RowDefinition]::new(); $rd.Height = [System.Windows.GridLength]::Auto; $grid.RowDefinitions.Add($rd) }
        $tile = New-WtShortcutTile $Items[$i] -OnChange $OnChange
        [System.Windows.Controls.Grid]::SetColumn($tile, ($i % 2) * 2); [System.Windows.Controls.Grid]::SetRow($tile, $rowIndex)
        [void]$grid.Children.Add($tile)
    }
    [void](Add-WtChild $panel $grid)
    $card
}

# 콜백은 달 이동만 맡는다. 날짜 이동은 코어의 CalendarHost 등록을 거친다.
function New-WtMiniCalendar([datetime]$Month, $Calendar, [scriptblock]$OnMonth) {
    $card = New-WtCard; Set-WtStyle $card 'Home.Card'
    $card.Tag = @{ Month = $Month; OnMonth = $OnMonth }
    $col = New-WtStack Vertical
    $header = [System.Windows.Controls.Grid]::new(); $header.Height = 28; $header.Margin = [System.Windows.Thickness]::new(0, 0, 0, 4)
    $monthText = New-WtText (Format-WtDate $Month 'yyyy년 M월') 'T.H2'; $monthText.VerticalAlignment = 'Center'
    [void]$header.Children.Add($monthText)
    $nav = New-WtStack Horizontal 4; $nav.HorizontalAlignment = 'Right'
    foreach ($step in -1, 1) {
        $button = New-WtButton '' -Kind Icon -Icon $(if ($step -lt 0) { 0xE76B } else { 0xE76C }) -ToolTip $(if ($step -lt 0) { '이전 달' } else { '다음 달' })
        [System.Windows.Automation.AutomationProperties]::SetName($button, [string]$button.ToolTip)
        $button.Tag = @{ Step = $step; Month = $Month; OnMonth = $OnMonth }
        $button.Add_Click({ param($s, $e) & $s.Tag.OnMonth ($s.Tag.Month.AddMonths($s.Tag.Step)) })
        [void](Add-WtChild $nav $button)
    }
    [void]$header.Children.Add($nav); [void](Add-WtChild $col $header)
    $week = [System.Windows.Controls.Primitives.UniformGrid]::new(); $week.Columns = 7; $week.Height = 20
    foreach ($name in '일', '월', '화', '수', '목', '금', '토') {
        $text = New-WtText $name 'T.CaptionMuted'; $text.TextAlignment = 'Center'; [void]$week.Children.Add($text)
    }
    [void](Add-WtChild $col $week)
    $days = [System.Windows.Controls.Primitives.UniformGrid]::new(); $days.Columns = 7; $days.Rows = 6
    $first = [datetime]::new($Month.Year, $Month.Month, 1); $start = $first.AddDays(-[int]$first.DayOfWeek)
    $hostAddon = Get-WtCalendarHost
    for ($i = 0; $i -lt 42; $i++) {
        $date = $start.AddDays($i); $mark = Get-WtCalendarMark $date $Calendar.Items
        $isToday = $date -eq [datetime]::Today; $inMonth = $date.Month -eq $Month.Month
        $weekend = $date.DayOfWeek -in [DayOfWeek]::Sunday, [DayOfWeek]::Saturday
        $button = [System.Windows.Controls.Button]::new(); Set-WtStyle $button 'Home.CalendarDay'
        $button.Tag = @{ Page = $(if ($hostAddon) { $hostAddon.Id } else { '' }); Date = $date }
        [System.Windows.Automation.AutomationProperties]::SetName($button, (ConvertTo-WtDateText $date))
        $button.IsEnabled = $null -ne $hostAddon
        $button.ToolTip = if ($Calendar.Errors.Count) { @($Calendar.Errors.Reason) -join "`n" } elseif ($mark.ToolTip) { $mark.ToolTip } else { Format-WtDate $date 'M월 d일 dddd' }
        $dateCircle = [System.Windows.Controls.Border]::new(); $dateCircle.Width = 22; $dateCircle.Height = 22; $dateCircle.CornerRadius = 11
        $number = New-WtText ([string]$date.Day) 'T.Sub'; $number.TextAlignment = 'Center'; $number.VerticalAlignment = 'Center'
        $painted = $inMonth -and $mark.Kind
        Set-WtResource $number Foreground $(if ($isToday) { 'B.OnAccent' } elseif (-not $inMonth) { 'B.Text.Disabled' } elseif ($painted) { $mark.Fore } elseif ($weekend) { 'B.Text.Tertiary' } else { 'B.Text.Primary' })
        if ($isToday) { Set-WtResource $dateCircle Background 'B.Accent'; $number.FontWeight = 'SemiBold' }
        elseif ($painted) { Set-WtResource $dateCircle Background $mark.Back }
        $dateCircle.Child = $number
        $button.Content = $dateCircle
        $button.Add_Click({ param($s, $e) if ($s.Tag.Page) { Open-WtPage -Id $s.Tag.Page -Args @{ Date = $s.Tag.Date } } })
        [void]$days.Children.Add($button)
    }
    [void](Add-WtChild $col $days)
    $legend = New-WtStack Horizontal 16; $legend.Margin = [System.Windows.Thickness]::new(0, 8, 0, 0)
    foreach ($entry in @(@('업무외', 'B.Cal.Overtime.Bg'), @('휴가', 'B.Cal.Leave.Bg'), @('휴무일', 'B.Status.Error.Bg'))) {
        $item = New-WtStack Horizontal 6
        $swatch = [System.Windows.Controls.Border]::new(); $swatch.Width = 12; $swatch.Height = 12; $swatch.CornerRadius = 6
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
    $header.Margin = [System.Windows.Thickness]::new(0)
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
    $canvas = [System.Windows.Controls.Canvas]::new(); $canvas.Height = 116; $canvas.Margin = [System.Windows.Thickness]::new(0, 8, 0, 0)
    # 그날 적용되는 업무시간 규칙(설계 15.1)
    $workHours = Get-WtWorkHours -Date $Date
    $workStart = (ConvertFrom-WtTimeText $workHours['work.start']).TotalMinutes
    $workEnd = (ConvertFrom-WtTimeText $workHours['work.end']).TotalMinutes
    $rangeStart = $workStart - 60; $rangeEnd = $workEnd + 120
    $rail = [System.Windows.Controls.Border]::new(); $rail.Height = 20; $rail.CornerRadius = 2
    Set-WtResource $rail Background 'B.Bg.Subtle'
    [System.Windows.Controls.Canvas]::SetTop($rail, 44); [void]$canvas.Children.Add($rail)
    $work = [System.Windows.Controls.Border]::new(); $work.Height = 20
    Set-WtResource $work Background 'B.Cal.Work'
    [System.Windows.Controls.Canvas]::SetTop($work, 44); [void]$canvas.Children.Add($work)
    $ticks = [System.Collections.Generic.List[object]]::new()
    $minutes = @($rangeStart) + @(for ($minute = [Math]::Ceiling(($rangeStart + 1) / 120) * 120; $minute -lt $rangeEnd; $minute += 120) { $minute }) + @($rangeEnd)
    foreach ($minute in $minutes) {
        $text = New-WtText ($Date.AddMinutes($minute).ToString('HH', [Globalization.CultureInfo]::InvariantCulture)) 'T.CaptionMuted'
        $text.Width = 24; $text.TextAlignment = if ($minute -eq $rangeStart) { 'Left' } elseif ($minute -eq $rangeEnd) { 'Right' } else { 'Center' }
        [System.Windows.Controls.Canvas]::SetTop($text, 24); [void]$canvas.Children.Add($text)
        $ticks.Add(@{ Text = $text; Minute = $minute })
    }
    $events = [System.Collections.Generic.List[object]]::new()
    foreach ($entry in @($Items | Where-Object { -not $_.AllDay } | Sort-Object Start, End, Title)) {
        $a = ($entry.Start - $Date.Date).TotalMinutes; $b = if ($entry.End -gt $entry.Start) { ($entry.End - $Date.Date).TotalMinutes } else { $a }
        $button = [System.Windows.Controls.Button]::new(); Set-WtStyle $button 'Home.TimelineEvent'
        $button.Tag = @{ Page = $Page; Date = $Date; Id = $entry.Id }; $button.ToolTip = $entry.ToolTip
        [System.Windows.Automation.AutomationProperties]::SetName($button, $entry.Title)
        $button.Add_Click({ param($s, $e) Open-WtPage -Id $s.Tag.Page -Args @{ Date = $s.Tag.Date; Id = $s.Tag.Id } })
        if ($a -lt $rangeStart -or $b -gt $rangeEnd) {
            $markers = [System.Windows.Controls.Grid]::new(); $markers.Width = 10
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
    [System.Windows.Controls.Canvas]::SetRight($more, 0); [System.Windows.Controls.Canvas]::SetTop($more, 70); [void]$canvas.Children.Add($more)
    $nowLine = [System.Windows.Controls.Border]::new(); $nowLine.Width = 2; $nowLine.Height = 28; $nowLine.IsHitTestVisible = $false
    Set-WtResource $nowLine Background 'B.Text.Primary'; [System.Windows.Controls.Canvas]::SetTop($nowLine, 40); [void]$canvas.Children.Add($nowLine)
    $nowLabel = New-WtText '' 'T.Sub'; Set-WtResource $nowLabel Foreground 'B.Text.Primary'; $nowLabel.Width = 96; $nowLabel.TextAlignment = 'Center'; $nowLabel.IsHitTestVisible = $false
    [System.Windows.Controls.Canvas]::SetTop($nowLabel, 0); [void]$canvas.Children.Add($nowLabel)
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
function Measure-WtTimelinePart($Element, [System.Windows.Size]$Size) {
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
    [System.Windows.Controls.Canvas]::SetLeft($state.Work, $width * ($state.WorkStart - $state.Start) / $span)
    foreach ($tick in $state.Ticks) {
        $x = $width * ($tick.Minute - $state.Start) / $span
        [System.Windows.Controls.Canvas]::SetLeft($tick.Text, [Math]::Clamp($x - 12, 0, $width - 24))
    }
    # 막대는 두 줄까지 쌓고, 넘치면 숨긴 뒤 오른쪽에 +n으로 묶는다.
    # [Math]::Max · Min의 첫 값은 0.0처럼 실수로 쓴다: PowerShell은 Max(0, 636.67)을 정수 판으로 불러 637을 돌려주고,
    # 올림된 이름 자리가 오른쪽 끝을 넘어 숨겨졌다(11-22 재확인, 배율 150%)
    $ends =@([double]::NegativeInfinity, [double]::NegativeInfinity); $hidden = [System.Collections.Generic.List[object]]::new(); $placed = [System.Collections.Generic.List[object]]::new()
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
    $infinite = [System.Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity)
    foreach ($item in $placed) {
        $event = $item.Event; $button = $event.Button
        $button.Width = $item.Width; $button.Height = if ($stacked) { 8 } else { 14 }
        if ($button.Content) { $button.Content.Width = $item.Width }  # 범위 밖 표시를 양 끝에 맞춘다.
        $top = if ($stacked) { 46 + $item.Lane * 8 } else { 47 }
        [System.Windows.Controls.Canvas]::SetLeft($button, $item.X); [System.Windows.Controls.Canvas]::SetTop($button, $top)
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
            if ($null -ne $alarmX) { [System.Windows.Controls.Canvas]::SetLeft($alarm, $alarmX); [System.Windows.Controls.Canvas]::SetTop($alarm, $top - 2) }
        }
        $event.Caption.MaxWidth = $width
        $item.CaptionWidth = Measure-WtTimelinePart $event.Caption $infinite
    }
    # 이름은 막대 시작에 두고, 오른쪽 끝(첫 줄은 +n 앞)을 넘으면 끝에 맞춘다. 앞 이름과 12 안으로 붙으면 둘째 줄, 둘째 줄도 겹치면 쓰지 않는다.
    # +n은 이름 첫 줄의 오른쪽 끝이고, 숨긴 막대와 막대는 보여도 이름을 못 놓은 일정을 함께 센다(11-24 실사용: 넷째 막대 이름이 빠지고 +n에도 없었다).
    # 첫 줄 이름은 +n 앞 12까지만 쓰므로, +n이 생기거나 자릿수가 바뀌면 이름 자리를 다시 정한다(몇 번이면 굳는다)
    $assumed = $hidden.Count; $unnamed = [System.Collections.Generic.List[object]]::new()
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
            [System.Windows.Controls.Canvas]::SetLeft($caption, $captionX); [System.Windows.Controls.Canvas]::SetTop($caption, 70 + $line * 18)
        }
        if ($hidden.Count + $unnamed.Count -eq $assumed) { break }
        $assumed = $hidden.Count + $unnamed.Count
    }
    $rest = @(@($hidden) + @($unnamed) | Sort-Object { $_.Start }, { $_.End })
    $state.More.Text = "+$($rest.Count)"; $state.More.ToolTip = @($rest | ForEach-Object { $_.Entry.ToolTip }) -join "`n`n"
    $state.More.Visibility = if ($rest.Count) { 'Visible' } else { 'Collapsed' }
    $minute = ($state.Now - $state.Date.Date).TotalMinutes
    $visible = $minute -ge $state.Start -and $minute -le $state.End
    $state.Line.Visibility = $state.Label.Visibility = if ($visible) { 'Visible' } else { 'Collapsed' }
    if ($visible) {
        $x = $width * ($minute - $state.Start) / $span
        [System.Windows.Controls.Canvas]::SetLeft($state.Line, $x - 1)
        [System.Windows.Controls.Canvas]::SetLeft($state.Label, [Math]::Clamp($x - 48, 0, $width - 96))
        $state.Label.Text = '지금 ' + $state.Now.ToString('HH:mm', [Globalization.CultureInfo]::InvariantCulture)
    }
}

# 표 머리와 목록은 같은 폭을 쓴다. 실제 세로 막대가 보이는 동안만 그 폭을 뺀다.
function Register-WtTableHead($Head, $List) {
    $script:tableHeads.Remove($List) | Out-Null
    $script:tableHeads.Add($List, @{ Head = $Head; Padding = $Head.Padding })
    $List.AddHandler([System.Windows.Controls.ScrollViewer]::ScrollChangedEvent, [System.Windows.Controls.ScrollChangedEventHandler]{
        param($s, $e)
        Update-WtTableHead $s
    })
    $List.Add_Loaded({ param($s, $e) Update-WtTableHead $s })
    Update-WtTableHead $List
}
function Update-WtTableHead($List) {
    $state = $null
    if (-not $script:tableHeads.TryGetValue($List, [ref]$state)) { return }
    $scroll = Get-WtVisualChild $List ([System.Windows.Controls.ScrollViewer])
    $width = 0
    if ($scroll -and $scroll.ComputedVerticalScrollBarVisibility -eq 'Visible') {
        $bar = $scroll.Template.FindName('PART_VerticalScrollBar', $scroll)
        if ($bar) { $width = $bar.ActualWidth; if ($width -le 0) { $width = $bar.Width } }
    }
    $p = $state.Padding
    $state.Head.Padding = [System.Windows.Thickness]::new($p.Left, $p.Top, $p.Right + $width, $p.Bottom)
}

# 본문 표의 열 폭(값 문서 8절 메모 「표」). 표는 가로 스크롤 칸 안의 문서에 있다(Markdown.psm1 New-WtMdTableBox):
#   칸 = 블록(BlockUIContainer) > 스크롤(ScrollViewer) > 읽기 전용 상자(RichTextBox) > 문서 > 표
# 열은 그 열의 가장 긴 낱말 폭(칸 좌우 여백 포함, 최대 $script:tableColumnMax)보다 좁히지 않는다.
# 다 들어가면 가로 스크롤을 끄고 열 비율을 지키며 글 폭을 채운다. 안 들어가면 상자 폭을 최소 폭 합으로 두고 표만 가로로 스크롤한다.
$script:tableColumnMax = 360
function Set-WtDocumentTableWidths($Table) {
    if (-not $Table.Tag -or -not $Table.Tag.Weights) { return }
    $box = if ($Table.Parent -is [System.Windows.Documents.FlowDocument]) { $Table.Parent.Parent }
    $scroll = if ($box -is [System.Windows.Controls.RichTextBox]) { $box.Parent }
    $holder = if ($scroll -is [System.Windows.Controls.ScrollViewer]) { $scroll.Parent }
    if ($holder -isnot [System.Windows.Documents.BlockUIContainer]) { return }   # 칸 밖의 표(다른 곳에서 직접 만든 문서)는 다루지 않는다
    $parent = $holder.Parent
    $inset = $holder.Margin.Left + $holder.Margin.Right + $holder.Padding.Left + $holder.Padding.Right
    while ($parent -and $parent -isnot [System.Windows.Controls.RichTextBox]) {
        if ($parent -is [System.Windows.Documents.Block]) {
            $inset += $parent.Padding.Left + $parent.Padding.Right + $parent.Margin.Left + $parent.Margin.Right
        } elseif ($parent -is [System.Windows.Documents.FlowDocument]) {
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
        $pending = [System.Collections.Generic.List[int]]::new()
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
            $Table.Columns[$i].Width = [System.Windows.GridLength]::new($star, 'Star')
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
    } elseif (-not [double]::IsNaN($box.Width)) { $box.ClearValue([System.Windows.FrameworkElement]::WidthProperty) }
    $Table.Tag.Laid = $true   # 폭을 정했다(가로 위치 되살리기는 이 뒤에, Markdown.psm1 Restore-WtMdTableScroll)
}

# 표 열마다 가장 긴 낱말 폭 + 칸 좌우 여백(최대 $script:tableColumnMax). 글은 그린 뒤 바뀌지 않으므로 글꼴이 같으면 잰 값을 다시 쓴다
function Get-WtDocumentTableMinimum($Table) {
    $key = '{0}|{1}' -f $Table.FontSize, $Table.FontFamily.Source
    if ($Table.Tag.MinimumKey -ceq $key -and $Table.Tag.Minimum) { return , $Table.Tag.Minimum }
    $n = $Table.Columns.Count
    $minimum = [double[]]::new($n)
    $measure = [System.Windows.Controls.TextBlock]::new()
    $infinite = [System.Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity)
    foreach ($group in $Table.RowGroups) {
        foreach ($row in $group.Rows) {
            for ($i = 0; $i -lt $n; $i++) {
                $cell = $row.Cells[$i]
                $measure.FontFamily = $cell.FontFamily; $measure.FontSize = $cell.FontSize; $measure.FontWeight = $cell.FontWeight
                $text = [System.Windows.Documents.TextRange]::new($cell.ContentStart, $cell.ContentEnd).Text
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
            if ($block -is [System.Windows.Documents.Table]) {
                Set-WtDocumentTableWidths $block
                foreach ($group in $block.RowGroups) { foreach ($row in $group.Rows) { foreach ($cell in $row.Cells) { Update-DocumentBlocks $cell.Blocks } } }
            } elseif ($block -is [System.Windows.Documents.BlockUIContainer]) {
                # 가로 스크롤 칸 안의 표
                $scroll = $block.Child
                if ($scroll -is [System.Windows.Controls.ScrollViewer] -and $scroll.Content -is [System.Windows.Controls.RichTextBox] -and $scroll.Content.Document) {
                    Update-DocumentBlocks $scroll.Content.Document.Blocks
                }
            } elseif ($block -is [System.Windows.Documents.Section]) { Update-DocumentBlocks $block.Blocks }
            elseif ($block -is [System.Windows.Documents.List]) { foreach ($item in $block.ListItems) { Update-DocumentBlocks $item.Blocks } }
        }
    }
    Update-DocumentBlocks $View.Document.Blocks
}

# 표(DataGrid)의 고정 폭 열을 글자 크기 배율만큼 넓히거나 좁힌다(디자인 5절 · 7절 표: 글자를 키우면 칸도 같은 비율로).
# 처음 부를 때의 폭(XAML에 적은 배율 1 기준값)을 열마다 기억한다. 나머지 폭(*) 열은 남는 폭을 그대로 쓴다.
# 열은 시각 트리 밖이라 DynamicResource로 묶을 수 없어서, 표를 만들 때 · 글자 크기가 바뀔 때 부른다
$script:columnBase = [System.Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()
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
        if ($column.Width.Value -ne $width -or -not $column.Width.IsAbsolute) { $column.Width = [System.Windows.Controls.DataGridLength]::new($width) }
    }
}
Export-ModuleMember -Function Register-WtTableHead, Update-WtTableHead, Set-WtDocumentTableWidths, Set-WtDocumentTablesLayout, Set-WtTableColumnScale

# 지난 일정은 흐리게, 다음 일정은 진하게, 그 뒤는 옅게 칠한다.
function Update-WtTimelineNow($Timeline, [datetime]$Now = (Get-Date)) {
    $state = $Timeline.Tag; $state.Now = $Now; $nextFound = $false
    foreach ($event in $state.Events) {
        $entry = $event.Entry
        $past = $(if ($entry.End -gt $entry.Start) { $entry.End } else { $entry.Start }) -le $Now
        $look = if ($past) { 'past' } elseif (-not $nextFound) { 'next' } else { 'later' }
        if ($look -eq 'next') { $nextFound = $true }
        Set-WtResource $event.Button Background $(switch ($look) { 'past' { 'B.Border.Strong' } 'next' { 'B.Accent' } default { 'B.Accent.Later' } })
        Set-WtResource $event.Caption Foreground $(switch ($look) { 'past' { 'B.Text.Tertiary' } 'next' { 'B.Text.Primary' } default { 'B.Text.Secondary' } })
        $event.Caption.FontWeight = if ($look -eq 'next') { 'SemiBold' } else { 'Normal' }
    }
    Set-WtTimelineLayout $Timeline
}

# 홈 제목 아래 다음 일정 줄. 남은 일정이 없으면 숨긴다.
function New-WtNextEventLine([object[]]$Items) {
    $line = New-WtStack Horizontal 8; $line.Margin = [System.Windows.Thickness]::new(0, 6, 0, 0)
    $pill = [System.Windows.Controls.Border]::new(); Set-WtStyle $pill 'Home.NextPill'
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

# ---- 따로 뜨는 창 (일정 2단계: 메모 새 창) -----------------------------------------------------------
# 앱 창과 같은 32 제목 줄(표식 · 제목 · 최대화 · 닫기) + 도구 줄 40 + 흰 카드 본문. 모양은 여기서만 정하고, 내용은 부르는 탭이 채운다.
# 앱 창이 떠 있으면 Owner로 붙여 함께 숨고 닫히며, 앱 창의 테마 자원을 합친다(New-WtModal과 같음).
function Get-WtSideWindowXaml {
@'
<Window {NS} Width="640" Height="560" MinWidth="400" MinHeight="300" WindowStyle="None" ResizeMode="CanResize" ShowInTaskbar="False"
    WindowStartupLocation="CenterOwner" UseLayoutRounding="True" SnapsToDevicePixels="True" TextOptions.TextFormattingMode="Ideal"
    FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Body}" Foreground="{DynamicResource B.Text}" Background="{DynamicResource B.Bg.Canvas}">
  <WindowChrome.WindowChrome>
    <WindowChrome CaptionHeight="32" ResizeBorderThickness="6" GlassFrameThickness="0" CornerRadius="0" UseAeroCaptionButtons="False"/>
  </WindowChrome.WindowChrome>
  <Grid x:Name="Frame">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
    <DockPanel Height="{DynamicResource F.Chrome.Height}">
      <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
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
    <DockPanel Grid.Row="1" Height="40" Margin="16,0,8,0">
      <StackPanel x:Name="ToolRight" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center"/>
      <StackPanel x:Name="ToolLeft" Orientation="Horizontal" VerticalAlignment="Center"/>
    </DockPanel>
    <Border x:Name="Body" Grid.Row="2" Style="{DynamicResource SideWindow.Body}"/>
  </Grid>
</Window>
'@
}

# 결과: @{ Window; Title(TextBlock); ToolLeft; ToolRight; Body(Border) }. 보이기(Show)는 부르는 쪽이 한다
function New-WtSideWindow([string]$Title, [double]$Width = 640, [double]$Height = 560, [switch]$Utility) {
    $xaml = if ($Utility) { Get-WtUtilityWindowXaml } else { Get-WtSideWindowXaml }
    $w = ConvertFrom-WtXaml $xaml
    $owner = if (Get-Command Get-WtWindow -ErrorAction Ignore) { Get-WtWindow } else { $null }
    if ($owner -and ($owner.IsVisible -or ($Utility -and [System.Windows.Interop.WindowInteropHelper]::new($owner).Handle -ne [IntPtr]::Zero))) {
        $w.Owner = $owner; $w.Resources.MergedDictionaries.Add($owner.Resources)
    } else { $w.WindowStartupLocation = 'CenterScreen'; $w.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary)) }
    $w.Width = $Width; $w.Height = $Height; $w.Title = $Title
    $named = Get-WtNamedElements $w $xaml
    $named.TitleText.Text = $Title
    if ($Utility) { $named.MinButton.Add_Click({ param($s, $e) [System.Windows.Window]::GetWindow($s).WindowState = 'Minimized' }) }
    $named.CloseButton.Add_Click({ param($s, $e) [System.Windows.Window]::GetWindow($s).Close() })
    $named.MaxButton.Add_Click({
            param($s, $e)
            $win = [System.Windows.Window]::GetWindow($s)
            $win.WindowState = if ($win.WindowState -eq 'Maximized') { 'Normal' } else { 'Maximized' }
        })
    # 최대화하면 WindowChrome이 창 테두리만큼 화면 밖으로 그리므로 그만큼 안쪽으로 당긴다
    $w.Add_StateChanged({
            param($s, $e)
            $max = $s.WindowState -eq 'Maximized'
            $s.FindName('MaxGlyph').Text = [string][char]$(if ($max) { 0xE923 } else { 0xE922 })
            $s.FindName('MaxButton').ToolTip = if ($max) { '이전 크기로 복원' } else { '최대화' }
            $edge = [System.Windows.SystemParameters]::WindowResizeBorderThickness
            $s.FindName('Frame').Margin = if ($max) { [System.Windows.Thickness]::new($edge.Left + 2, $edge.Top + 2, $edge.Right + 2, $edge.Bottom + 2) } else { [System.Windows.Thickness]::new(0) }
            $outline = $s.FindName('WindowBorder')
            if ($outline) { $outline.BorderThickness = [System.Windows.Thickness]::new($(if ($max) { 0 } else { 1 })) }
        })
    @{ Window = $w; Title = $named.TitleText; ToolLeft = $named.ToolLeft; ToolRight = $named.ToolRight; Body = $named.Body }
}

Export-ModuleMember -Function New-WtSideWindow

# 설정·도움말 전용 창. 다른 새 창의 크기·도구 줄에는 영향을 주지 않는다.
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

function New-WtUtilityWindow([string]$Title) { New-WtSideWindow $Title -Width 960 -Height 680 -Utility }
Export-ModuleMember -Function New-WtUtilityWindow

# ---- 빠른 적기 창 (단축키로 어디서든 띄우는 작은 창, 디자인 7절 「빠른 적기 창」) ------------------------------------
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
        if ($main.Icon) { $w.Icon = $main.Icon }
    } else { $w.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary)) }
    $w.Title = $Title
    $named = Get-WtNamedElements $w $xaml
    $named.TitleText.Text = $Title
    @{ Window = $w; Frame = $named.Frame; Title = $named.TitleText; Body = $named.Body; Close = $named.CloseButton }
}

# 자리: 작업 영역 가로 가운데, 위에서 96(알람 창이 쌓이는 오른쪽 아래와 겹치지 않게). 작업 영역이 낮으면 위 16까지 올린다. 왼쪽 위 점
function Get-WtCapturePlacement([System.Windows.Rect]$WorkArea, [double]$Width = 560, [double]$Height = 320) {
    $left = [Math]::Max($WorkArea.Left, [Math]::Round($WorkArea.Left + ($WorkArea.Width - $Width) / 2))
    $top = [Math]::Max($WorkArea.Top + 16, [Math]::Min($WorkArea.Top + 96, $WorkArea.Bottom - 16 - $Height))
    [System.Windows.Point]::new($left, $top)
}
Export-ModuleMember -Function New-WtCaptureWindow, Get-WtCapturePlacement

# 날짜 고르기. $Popup은 화면 안에 둔 Popup(창의 테마 자원을 물려받게)이고, 고르면 닫고 & $OnPick ([datetime])을 부른다.
# 쉬는 날 · 휴가 표시와 툴팁은 작은 달력과 같은 조회(Get-WtCalendarItems · Get-WtCalendarMark)다. 키: Esc 닫기, PageUp · PageDown 달 이동, 화살표 · Tab · Enter
function New-WtDayPicker($Popup, [scriptblock]$OnPick) {
    $picker = @{ Popup = $Popup; OnPick = $OnPick; Month = [datetime]::Today; Selected = $null; Today = [datetime]::Today; Days = [System.Collections.Generic.List[object]]::new(); MonthText = $null }
    $panel = [System.Windows.Controls.Border]::new(); Set-WtStyle $panel 'Picker.Panel'; $panel.Tag = $picker
    $col = New-WtStack
    $head = [System.Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Picker.Head'
    foreach ($step in -1, 1) {
        $tip = if ($step -lt 0) { '이전 달 (PageUp)' } else { '다음 달 (PageDown)' }
        $b = New-WtButton '' -Kind Icon -Icon $(if ($step -lt 0) { 0xE76B } else { 0xE76C }) -ToolTip $tip
        [System.Windows.Automation.AutomationProperties]::SetName($b, $tip)
        $b.Tag = @{ Picker = $picker; Step = $step }
        $b.Add_Click({ param($s, $e) $s.Tag.Picker.Month = $s.Tag.Picker.Month.AddMonths($s.Tag.Step); Update-WtDayPicker $s.Tag.Picker })
        [System.Windows.Controls.DockPanel]::SetDock($b, $(if ($step -lt 0) { 'Left' } else { 'Right' }))
        [void]$head.Children.Add($b)
    }
    $picker.MonthText = New-WtText '' 'Picker.Year'; [void]$head.Children.Add($picker.MonthText)
    $week = [System.Windows.Controls.Primitives.UniformGrid]::new(); Set-WtStyle $week 'Picker.Week'
    foreach ($name in '일', '월', '화', '수', '목', '금', '토') { $text = New-WtText $name 'T.CaptionMuted'; $text.TextAlignment = 'Center'; [void]$week.Children.Add($text) }
    $grid = [System.Windows.Controls.Primitives.UniformGrid]::new(); $grid.Columns = 7; $grid.Rows = 6
    [System.Windows.Input.KeyboardNavigation]::SetDirectionalNavigation($grid, [System.Windows.Input.KeyboardNavigationMode]::Contained)
    for ($i = 0; $i -lt 42; $i++) {
        $b = [System.Windows.Controls.Button]::new(); Set-WtStyle $b 'Home.CalendarDay'
        $circle = [System.Windows.Controls.Border]::new(); Set-WtStyle $circle 'Picker.DayCircle'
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
    if ($Key -eq [System.Windows.Input.Key]::Escape) { $Picker.Popup.IsOpen = $false; return $true }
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
        $mark = Get-WtCalendarMark $date $calendar.Items
        $inMonth = $date.Month -eq $first.Month; $chosen = $null -ne $Picker.Selected -and $date -eq $Picker.Selected.Date
        $painted = $inMonth -and $mark.Kind
        $day.Number.Text = [string]$date.Day
        Set-WtResource $day.Number FontWeight $(if ($date -eq $Picker.Today.Date) { 'F.BodyStrong.Weight' } else { 'F.Caption.Weight' })
        Set-WtResource $day.Number Foreground $(if ($chosen) { 'B.OnAccent' } elseif (-not $inMonth) { 'B.Text.Disabled' } elseif ($painted) { $mark.Fore } elseif ($date.DayOfWeek -in 'Saturday', 'Sunday') { 'B.Text.Tertiary' } else { 'B.Text.Primary' })
        if ($chosen) { Set-WtResource $day.Circle Background 'B.Accent' } elseif ($painted) { Set-WtResource $day.Circle Background $mark.Back } else { $day.Circle.ClearValue([System.Windows.Controls.Border]::BackgroundProperty) }
        $label = Format-WtDate $date 'M월 d일 dddd'
        $day.Button.ToolTip = if ($mark.ToolTip) { "$label`n$($mark.ToolTip)" } else { $label }
        [System.Windows.Automation.AutomationProperties]::SetName($day.Button, (ConvertTo-WtDateText $date))
    }
}
# 고른 날($Selected, 없으면 오늘)의 달로 열고 그 날 칸에 포커스를 둔다
function Open-WtDayPicker($Picker, $Selected, [datetime]$Today) {
    $Picker.Selected = $Selected; $Picker.Today = $Today
    $Picker.Month = if ($null -ne $Selected) { $Selected } else { $Today }
    Update-WtDayPicker $Picker
    $Picker.Popup.IsOpen = $true
    $want = if ($null -ne $Selected) { $Selected.Date } else { $Today.Date }
    $target = @($Picker.Days | Where-Object { $_.Date -eq $want })[0].Button
    [void]$target.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Input, [Action]({ [void]$target.Focus() }.GetNewClosure()))
}

# 작업계획서 표의 고정 폭 열을 글자 크기 배율만큼 넓히거나 좁힌다(디자인 7절 표와 같은 규칙). 기준 폭은 스타일 사전의 Plan.Col.*
function Set-WtPlanColumns($Root) {
    $scale = Get-WtFontScale
    $styles = Get-WtStyleDictionary
    foreach ($name in 'Label', 'Side', 'Sign', 'Step', 'Time', 'Who') {
        $Root.Resources["Plan.Col.$name"] = [System.Windows.GridLength]::new([Math]::Round($styles["Plan.Col.$name"].Value * $scale))
    }
}
Export-ModuleMember -Function New-WtDayPicker, Update-WtDayPicker, Open-WtDayPicker, Invoke-WtDayPickerKey, Set-WtPlanColumns

# 기본 컨트롤이 먼저 처리한 Esc는 창에 오지 않는다. 남아 있는 펼침만 한 번 닫는다.
function Close-WtOpenTransient($Root) {
    if ($Root -is [System.Windows.Controls.Primitives.Popup] -and $Root.IsOpen) { $Root.IsOpen = $false; return $true }
    if ($Root -is [System.Windows.Controls.ComboBox] -and $Root.IsDropDownOpen) { $Root.IsDropDownOpen = $false; return $true }
    if ($Root -is [System.Windows.Controls.MenuItem] -and $Root.IsSubmenuOpen) { $Root.IsSubmenuOpen = $false; return $true }
    if ($Root -is [System.Windows.FrameworkElement] -and $Root.ContextMenu -and $Root.ContextMenu.IsOpen) { $Root.ContextMenu.IsOpen = $false; return $true }
    foreach ($child in [System.Windows.LogicalTreeHelper]::GetChildren($Root)) {
        if ($child -is [System.Windows.DependencyObject] -and (Close-WtOpenTransient $child)) { return $true }
    }
    $false
}
Export-ModuleMember -Function Close-WtOpenTransient
