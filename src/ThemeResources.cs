using System.Windows;
using System.Windows.Markup;

namespace WordCraft
{
    public static class ThemeResources
    {
        public static ResourceDictionary GetThemeDictionary()
        {
            const string xaml =
"<ResourceDictionary xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation' " +
"                    xmlns:x='http://schemas.microsoft.com/winfx/2006/xaml'>" +

// Primary Rounded Button
"  <Style x:Key='PrimaryBtnStyle' TargetType='Button'>" +
"    <Setter Property='Background' Value='#2563EB'/>" +
"    <Setter Property='Foreground' Value='#FFFFFF'/>" +
"    <Setter Property='BorderBrush' Value='#2563EB'/>" +
"    <Setter Property='BorderThickness' Value='1'/>" +
"    <Setter Property='Padding' Value='10,4'/>" +
"    <Setter Property='FontSize' Value='11'/>" +
"    <Setter Property='FontWeight' Value='SemiBold'/>" +
"    <Setter Property='Cursor' Value='Hand'/>" +
"    <Setter Property='Template'>" +
"      <Setter.Value>" +
"        <ControlTemplate TargetType='Button'>" +
"          <Border x:Name='bd' Background='{TemplateBinding Background}' BorderBrush='{TemplateBinding BorderBrush}' BorderThickness='{TemplateBinding BorderThickness}' CornerRadius='6' Padding='{TemplateBinding Padding}'>" +
"            <ContentPresenter HorizontalAlignment='{TemplateBinding HorizontalContentAlignment}' VerticalAlignment='Center'/>" +
"          </Border>" +
"          <ControlTemplate.Triggers>" +
"            <Trigger Property='IsMouseOver' Value='True'><Setter TargetName='bd' Property='Background' Value='#1D4ED8'/><Setter TargetName='bd' Property='BorderBrush' Value='#1D4ED8'/></Trigger>" +
"            <Trigger Property='IsPressed' Value='True'><Setter TargetName='bd' Property='Background' Value='#1E40AF'/></Trigger>" +
"            <Trigger Property='IsEnabled' Value='False'><Setter TargetName='bd' Property='Opacity' Value='0.5'/></Trigger>" +
"          </ControlTemplate.Triggers>" +
"        </ControlTemplate>" +
"      </Setter.Value>" +
"    </Setter>" +
"  </Style>" +

// Secondary White Button
"  <Style x:Key='SecondaryBtnStyle' TargetType='Button'>" +
"    <Setter Property='Background' Value='#FFFFFF'/>" +
"    <Setter Property='Foreground' Value='#1E293B'/>" +
"    <Setter Property='BorderBrush' Value='#D8E1EE'/>" +
"    <Setter Property='BorderThickness' Value='1'/>" +
"    <Setter Property='Padding' Value='9,4'/>" +
"    <Setter Property='FontSize' Value='11'/>" +
"    <Setter Property='Cursor' Value='Hand'/>" +
"    <Setter Property='Template'>" +
"      <Setter.Value>" +
"        <ControlTemplate TargetType='Button'>" +
"          <Border x:Name='bd' Background='{TemplateBinding Background}' BorderBrush='{TemplateBinding BorderBrush}' BorderThickness='{TemplateBinding BorderThickness}' CornerRadius='6' Padding='{TemplateBinding Padding}'>" +
"            <ContentPresenter HorizontalAlignment='{TemplateBinding HorizontalContentAlignment}' VerticalAlignment='Center'/>" +
"          </Border>" +
"          <ControlTemplate.Triggers>" +
"            <Trigger Property='IsMouseOver' Value='True'><Setter TargetName='bd' Property='Background' Value='#F1F5F9'/><Setter TargetName='bd' Property='BorderBrush' Value='#94A3B8'/></Trigger>" +
"            <Trigger Property='IsPressed' Value='True'><Setter TargetName='bd' Property='Background' Value='#E2E8F0'/></Trigger>" +
"          </ControlTemplate.Triggers>" +
"        </ControlTemplate>" +
"      </Setter.Value>" +
"    </Setter>" +
"  </Style>" +

// Soft Pill Chip Button
"  <Style x:Key='ChipBtnStyle' TargetType='Button'>" +
"    <Setter Property='Background' Value='#EFF6FF'/>" +
"    <Setter Property='Foreground' Value='#1D4ED8'/>" +
"    <Setter Property='BorderBrush' Value='#BFDBFE'/>" +
"    <Setter Property='BorderThickness' Value='1'/>" +
"    <Setter Property='Padding' Value='9,4'/>" +
"    <Setter Property='FontSize' Value='11'/>" +
"    <Setter Property='Cursor' Value='Hand'/>" +
"    <Setter Property='Template'>" +
"      <Setter.Value>" +
"        <ControlTemplate TargetType='Button'>" +
"          <Border x:Name='bd' Background='{TemplateBinding Background}' BorderBrush='{TemplateBinding BorderBrush}' BorderThickness='{TemplateBinding BorderThickness}' CornerRadius='12' Padding='{TemplateBinding Padding}'>" +
"            <ContentPresenter HorizontalAlignment='Center' VerticalAlignment='Center'/>" +
"          </Border>" +
"          <ControlTemplate.Triggers>" +
"            <Trigger Property='IsMouseOver' Value='True'><Setter TargetName='bd' Property='Background' Value='#DBEAFE'/><Setter TargetName='bd' Property='BorderBrush' Value='#60A5FA'/></Trigger>" +
"            <Trigger Property='IsPressed' Value='True'><Setter TargetName='bd' Property='Background' Value='#BFDBFE'/></Trigger>" +
"          </ControlTemplate.Triggers>" +
"        </ControlTemplate>" +
"      </Setter.Value>" +
"    </Setter>" +
"  </Style>" +

// Fixed Navigation Pill Button (Inactive / Active)
"  <Style x:Key='NavTabBtnStyle' TargetType='Button'>" +
"    <Setter Property='Background' Value='Transparent'/>" +
"    <Setter Property='Foreground' Value='#475569'/>" +
"    <Setter Property='BorderThickness' Value='0'/>" +
"    <Setter Property='Padding' Value='6,6'/>" +
"    <Setter Property='FontSize' Value='11.5'/>" +
"    <Setter Property='FontWeight' Value='Normal'/>" +
"    <Setter Property='Cursor' Value='Hand'/>" +
"    <Setter Property='Template'>" +
"      <Setter.Value>" +
"        <ControlTemplate TargetType='Button'>" +
"          <Border x:Name='bd' Background='{TemplateBinding Background}' CornerRadius='7' Padding='{TemplateBinding Padding}'>" +
"            <ContentPresenter HorizontalAlignment='Center' VerticalAlignment='Center'/>" +
"          </Border>" +
"          <ControlTemplate.Triggers>" +
"            <Trigger Property='IsMouseOver' Value='True'><Setter TargetName='bd' Property='Background' Value='#E2E8F0'/></Trigger>" +
"          </ControlTemplate.Triggers>" +
"        </ControlTemplate>" +
"      </Setter.Value>" +
"    </Setter>" +
"  </Style>" +

"  <Style x:Key='NavTabBtnActiveStyle' TargetType='Button'>" +
"    <Setter Property='Background' Value='#FFFFFF'/>" +
"    <Setter Property='Foreground' Value='#1D4ED8'/>" +
"    <Setter Property='BorderBrush' Value='#BFDBFE'/>" +
"    <Setter Property='BorderThickness' Value='1'/>" +
"    <Setter Property='Padding' Value='6,6'/>" +
"    <Setter Property='FontSize' Value='11.5'/>" +
"    <Setter Property='FontWeight' Value='SemiBold'/>" +
"    <Setter Property='Cursor' Value='Hand'/>" +
"    <Setter Property='Template'>" +
"      <Setter.Value>" +
"        <ControlTemplate TargetType='Button'>" +
"          <Border x:Name='bd' Background='{TemplateBinding Background}' BorderBrush='{TemplateBinding BorderBrush}' BorderThickness='{TemplateBinding BorderThickness}' CornerRadius='7' Padding='{TemplateBinding Padding}'>" +
"            <ContentPresenter HorizontalAlignment='Center' VerticalAlignment='Center'/>" +
"          </Border>" +
"        </ControlTemplate>" +
"      </Setter.Value>" +
"    </Setter>" +
"  </Style>" +

// Modern Pill Toggle Switch (Track Changes)
"  <Style x:Key='ModernToggleStyle' TargetType='ToggleButton'>" +
"    <Setter Property='Foreground' Value='#FFFFFF'/>" +
"    <Setter Property='FontSize' Value='11'/>" +
"    <Setter Property='Cursor' Value='Hand'/>" +
"    <Setter Property='Template'>" +
"      <Setter.Value>" +
"        <ControlTemplate TargetType='ToggleButton'>" +
"          <Border x:Name='pill' Background='#33FFFFFF' BorderBrush='#66FFFFFF' BorderThickness='1' CornerRadius='12' Padding='9,3'>" +
"            <StackPanel Orientation='Horizontal'>" +
"              <Ellipse x:Name='dot' Width='7' Height='7' Fill='#CBD5E1' Margin='0,0,5,0' VerticalAlignment='Center'/>" +
"              <ContentPresenter VerticalAlignment='Center'/>" +
"            </StackPanel>" +
"          </Border>" +
"          <ControlTemplate.Triggers>" +
"            <Trigger Property='IsChecked' Value='True'>" +
"              <Setter TargetName='pill' Property='Background' Value='#F59E0B'/>" +
"              <Setter TargetName='pill' Property='BorderBrush' Value='#FDE68A'/>" +
"              <Setter TargetName='dot' Property='Fill' Value='#FFFFFF'/>" +
"            </Trigger>" +
"            <Trigger Property='IsMouseOver' Value='True'>" +
"              <Setter TargetName='pill' Property='Opacity' Value='0.92'/>" +
"            </Trigger>" +
"          </ControlTemplate.Triggers>" +
"        </ControlTemplate>" +
"      </Setter.Value>" +
"    </Setter>" +
"  </Style>" +

// Rounded Modern TextBox
"  <Style TargetType='TextBox'>" +
"    <Setter Property='Background' Value='#FFFFFF'/>" +
"    <Setter Property='Foreground' Value='#0F172A'/>" +
"    <Setter Property='BorderBrush' Value='#CBD5E1'/>" +
"    <Setter Property='BorderThickness' Value='1'/>" +
"    <Setter Property='Padding' Value='5,3'/>" +
"    <Setter Property='FontSize' Value='11.5'/>" +
"    <Setter Property='Template'>" +
"      <Setter.Value>" +
"        <ControlTemplate TargetType='TextBox'>" +
"          <Border x:Name='bd' Background='{TemplateBinding Background}' BorderBrush='{TemplateBinding BorderBrush}' BorderThickness='{TemplateBinding BorderThickness}' CornerRadius='5'>" +
"            <ScrollViewer x:Name='PART_ContentHost' Margin='1'/>" +
"          </Border>" +
"          <ControlTemplate.Triggers>" +
"            <Trigger Property='IsKeyboardFocused' Value='True'><Setter TargetName='bd' Property='BorderBrush' Value='#2563EB'/></Trigger>" +
"          </ControlTemplate.Triggers>" +
"        </ControlTemplate>" +
"      </Setter.Value>" +
"    </Setter>" +
"  </Style>" +

// Modern Circular-Thumb Slider
"  <Style x:Key='ModernSliderStyle' TargetType='Slider'>" +
"    <Setter Property='Height' Value='20'/>" +
"    <Setter Property='Template'>" +
"      <Setter.Value>" +
"        <ControlTemplate TargetType='Slider'>" +
"          <Grid VerticalAlignment='Center'>" +
"            <Border Height='4' CornerRadius='2' Background='#DCE3EE' VerticalAlignment='Center'/>" +
"            <Track x:Name='PART_Track'>" +
"              <Track.DecreaseRepeatButton>" +
"                <RepeatButton Command='Slider.DecreaseLarge'>" +
"                  <RepeatButton.Template>" +
"                    <ControlTemplate TargetType='RepeatButton'>" +
"                      <Border Height='4' CornerRadius='2' Background='#3B82F6'/>" +
"                    </ControlTemplate>" +
"                  </RepeatButton.Template>" +
"                </RepeatButton>" +
"              </Track.DecreaseRepeatButton>" +
"              <Track.IncreaseRepeatButton>" +
"                <RepeatButton Command='Slider.IncreaseLarge'>" +
"                  <RepeatButton.Template>" +
"                    <ControlTemplate TargetType='RepeatButton'>" +
"                      <Border Height='4' Background='Transparent'/>" +
"                    </ControlTemplate>" +
"                  </RepeatButton.Template>" +
"                </RepeatButton>" +
"              </Track.IncreaseRepeatButton>" +
"              <Track.Thumb>" +
"                <Thumb>" +
"                  <Thumb.Template>" +
"                    <ControlTemplate TargetType='Thumb'>" +
"                      <Ellipse Width='14' Height='14' Fill='#FFFFFF' Stroke='#2563EB' StrokeThickness='2' Cursor='Hand'/>" +
"                    </ControlTemplate>" +
"                  </Thumb.Template>" +
"                </Thumb>" +
"              </Track.Thumb>" +
"            </Track>" +
"          </Grid>" +
"        </ControlTemplate>" +
"      </Setter.Value>" +
"    </Setter>" +
"  </Style>" +

// Mini Ghost Action Button for Outline rows
"  <Style x:Key='MiniTagBtnStyle' TargetType='Button'>" +
"    <Setter Property='Background' Value='#F1F5F9'/>" +
"    <Setter Property='Foreground' Value='#334155'/>" +
"    <Setter Property='BorderBrush' Value='#E2E8F0'/>" +
"    <Setter Property='BorderThickness' Value='1'/>" +
"    <Setter Property='Padding' Value='4,1'/>" +
"    <Setter Property='FontSize' Value='9.5'/>" +
"    <Setter Property='Cursor' Value='Hand'/>" +
"    <Setter Property='Template'>" +
"      <Setter.Value>" +
"        <ControlTemplate TargetType='Button'>" +
"          <Border x:Name='bd' Background='{TemplateBinding Background}' BorderBrush='{TemplateBinding BorderBrush}' BorderThickness='{TemplateBinding BorderThickness}' CornerRadius='4' Padding='{TemplateBinding Padding}'>" +
"            <ContentPresenter HorizontalAlignment='Center' VerticalAlignment='Center'/>" +
"          </Border>" +
"          <ControlTemplate.Triggers>" +
"            <Trigger Property='IsMouseOver' Value='True'><Setter TargetName='bd' Property='Background' Value='#DBEAFE'/><Setter TargetName='bd' Property='BorderBrush' Value='#93C5FD'/></Trigger>" +
"          </ControlTemplate.Triggers>" +
"        </ControlTemplate>" +
"      </Setter.Value>" +
"    </Setter>" +
"  </Style>" +

// Wide List Action Card Button
"  <Style x:Key='WideCardBtnStyle' TargetType='Button'>" +
"    <Setter Property='Background' Value='#F8FAFC'/>" +
"    <Setter Property='BorderBrush' Value='#E2E8F0'/>" +
"    <Setter Property='BorderThickness' Value='1'/>" +
"    <Setter Property='Padding' Value='10,7'/>" +
"    <Setter Property='Cursor' Value='Hand'/>" +
"    <Setter Property='HorizontalContentAlignment' Value='Stretch'/>" +
"    <Setter Property='Template'>" +
"      <Setter.Value>" +
"        <ControlTemplate TargetType='Button'>" +
"          <Border x:Name='bd' Background='{TemplateBinding Background}' BorderBrush='{TemplateBinding BorderBrush}' BorderThickness='{TemplateBinding BorderThickness}' CornerRadius='8' Padding='{TemplateBinding Padding}'>" +
"            <ContentPresenter HorizontalAlignment='{TemplateBinding HorizontalContentAlignment}' VerticalAlignment='Center'/>" +
"          </Border>" +
"          <ControlTemplate.Triggers>" +
"            <Trigger Property='IsMouseOver' Value='True'><Setter TargetName='bd' Property='Background' Value='#EFF6FF'/><Setter TargetName='bd' Property='BorderBrush' Value='#93C5FD'/></Trigger>" +
"          </ControlTemplate.Triggers>" +
"        </ControlTemplate>" +
"      </Setter.Value>" +
"    </Setter>" +
"  </Style>" +

// Sleek Thin ScrollBar
"  <Style TargetType='ScrollBar'>" +
"    <Setter Property='Width' Value='6'/>" +
"    <Setter Property='Background' Value='Transparent'/>" +
"    <Setter Property='Template'>" +
"      <Setter.Value>" +
"        <ControlTemplate TargetType='ScrollBar'>" +
"          <Track x:Name='PART_Track' IsDirectionReversed='True'>" +
"            <Track.Thumb>" +
"              <Thumb>" +
"                <Thumb.Template>" +
"                  <ControlTemplate TargetType='Thumb'>" +
"                    <Border CornerRadius='3' Background='#CBD5E1' Margin='1'/>" +
"                  </ControlTemplate>" +
"                </Thumb.Template>" +
"              </Thumb>" +
"            </Track.Thumb>" +
"          </Track>" +
"        </ControlTemplate>" +
"      </Setter.Value>" +
"    </Setter>" +
"  </Style>" +

"</ResourceDictionary>";

            return (ResourceDictionary)XamlReader.Parse(xaml);
        }
    }
}
