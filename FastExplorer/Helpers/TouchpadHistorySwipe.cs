using System.Windows;

namespace FastExplorer.Helpers;

internal sealed class TouchpadHistorySwipe(Point firstOrigin, Point secondOrigin)
{
    // Touchpad coordinates are in hundredths of a millimetre.
    private const double DirectionLockDistance = 300;
    private const double CommitDistance = 1900;
    private const double MaxFingerDrift = 550;
    private int _direction;

    public bool IsRejected { get; private set; }
    public bool Back => _direction > 0;
    public double Progress { get; private set; }
    public bool IsReady => Progress >= 1;

    public void Update(Point first, Point second)
    {
        if (IsRejected)
            return;

        Vector firstMovement = first - firstOrigin;
        Vector secondMovement = second - secondOrigin;
        Vector movement = (firstMovement + secondMovement) / 2;
        double horizontal = Math.Abs(movement.X);
        double vertical = Math.Abs(movement.Y);

        // A large change in the relative finger positions belongs to a pinch or twist.
        if ((firstMovement - secondMovement).Length > MaxFingerDrift ||
            (vertical >= DirectionLockDistance && vertical > horizontal))
        {
            IsRejected = true;
            Progress = 0;
            return;
        }

        if (_direction == 0 && horizontal >= DirectionLockDistance && horizontal >= vertical * 1.5)
            _direction = Math.Sign(movement.X);

        Progress = Math.Clamp(_direction * movement.X / CommitDistance, 0, 1);
    }
}
