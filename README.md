# PARSEC VB6 - Space Shooter

An insspired space shooter game of the classic 1982 TI-99/4A game **Parsec** built in Visual Basic 6.

## About

Parsec was one of the most popular games for the Texas Instruments TI-99/4A home computer, known for its smooth scrolling, speech synthesis, and challenging gameplay. This project recreates that classic experience using Visual Basic 6, featuring all the iconic enemy types, the unique refueling cave mechanic, and the laser heat management system.

## Features

- **6 Enemy Types** - Each with unique behaviors:
  - **Swoopers** - Fast, non-firing enemies that dive at the player
  - **Urbites** - Armed fighters with twin lasers
  - **LTFs** (Light Triangular Fighters) - Streamlined and fast
  - **Dramites** - Armed cruisers with heavy firepower
  - **Saucers** - Attack from both sides of the screen
  - **Bynites** - Become invisible briefly after being hit
  - **Killer Satellites** - Bonus targets for extra points

- **Laser Heat System** - Your laser overheats with continuous fire. Manage your shots or be left defenseless while it cools down.

- **Fuel Management** - Your ship constantly consumes fuel. When fuel drops to 75%, 50%, or 20%, a refueling cave scrolls in from the right.

- **Refueling Caves** - Navigate through narrow cave tunnels to collect fuel pickups. Caves get progressively narrower each time.

- **Asteroid Belts** - Survive waves of asteroids between enemy formations.

- **Scrolling Terrain** - Ground structures (towers, domes, antennas, buildings, trees) continuously scroll across the bottom of the screen.

- **High Score System** - Top 10 scores saved to file.

- **Sound Effects** - Retro-style beep sounds for lasers, explosions, and game events.

- **Particle Explosions** - Animated explosion effects when enemies are destroyed.

## Requirements

- Windows OS
- Visual Basic 6 Runtime (included with most Windows installations)
- For development: Visual Basic 6 IDE

## How to Play

### Running the Game
1. Open `Parsec.vbp` in Visual Basic 6 IDE
2. Press F5 to run, or compile to EXE via File > Make Parsec.exe

### Controls

| Key | Action |
|-----|--------|
| **Arrow Keys** | Move ship (Up/Down/Left/Right) |
| **Spacebar** | Fire laser |
| **P** | Pause/Resume game |
| **1, 2, 3** | Set lift speed (ship vertical movement speed) |

### Gameplay Tips

- Watch your laser heat gauge - let it cool down between bursts
- Keep an eye on your fuel level - don't miss the refueling caves
- Position yourself at the cave entrance height before it scrolls to you
- Different enemies are worth different points
- Earn extra lives at score milestones

## Game Mechanics

### Scoring
- Enemy points vary by type (50-300 points)
- Asteroid destruction: 10 points each
- Bonus points for completing waves

### Fuel System
- Fuel depletes constantly during gameplay
- Refueling opportunity at 75%, 50%, and 20% fuel levels
- Successfully collecting the fuel pickup restores fuel to 100%
- Running out of fuel ends the game

### Laser Heat
- Each shot adds heat to your laser
- Overheated laser cannot fire until cooled
- Heat dissipates automatically over time
- Heat gauge changes color: Green > Yellow > Orange > Red

## Project Structure

```
pixelspace/
├── Parsec.vbp      # VB6 Project file
├── frmGame.frm     # Main game form (all game logic)
├── modGame.bas     # Helper module (utilities, high scores)
├── screenshots/    # Original Parsec reference images
└── README.md       # This file
```

## Building from Source

1. Install Visual Basic 6 (SP6 recommended)
2. Open `Parsec.vbp`
3. Go to File > Make Parsec.exe
4. Run the compiled executable

## Screenshots

*Screenshots of the VB6 recreation coming soon*

## Credits

- **Original Parsec** (1982) - Texas Instruments
- **VB6 Recreation** - PixelSpace

## License

This is a fan recreation for educational purposes. Parsec is a trademark of Texas Instruments. This project is not affiliated with or endorsed by Texas Instruments.

---

*"Alien craft attacking - Parsec!"*
