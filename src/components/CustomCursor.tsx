import React, { useEffect, useState } from 'react';
import { motion, useSpring, useMotionValue } from 'motion/react';

export const CustomCursor = () => {
  const [isVisible, setIsVisible] = useState(false);
  
  const mouseX = useMotionValue(0);
  const mouseY = useMotionValue(0);

  // Smooth spring configuration
  const springConfig = { damping: 25, stiffness: 200 };
  const cursorX = useSpring(mouseX, springConfig);
  const cursorY = useSpring(mouseY, springConfig);

  useEffect(() => {
    const handleMouseMove = (e: MouseEvent) => {
      mouseX.set(e.clientX);
      mouseY.set(e.clientY);
      if (!isVisible) setIsVisible(true);
    };

    const handleMouseLeave = () => setIsVisible(false);
    const handleMouseEnter = () => setIsVisible(true);

    window.addEventListener('mousemove', handleMouseMove);
    document.addEventListener('mouseleave', handleMouseLeave);
    document.addEventListener('mouseenter', handleMouseEnter);

    return () => {
      window.removeEventListener('mousemove', handleMouseMove);
      document.removeEventListener('mouseleave', handleMouseLeave);
      document.removeEventListener('mouseenter', handleMouseEnter);
    };
  }, [mouseX, mouseY, isVisible]);

  if (!isVisible) return null;

  return (
    <div className="fixed inset-0 pointer-events-none z-[9999] overflow-hidden">
      {/* Main Glowing Orb */}
      <motion.div
        style={{
          x: cursorX,
          y: cursorY,
          translateX: '-50%',
          translateY: '-50%',
        }}
        className="absolute w-8 h-8 rounded-full bg-purple-500/30 blur-sm border border-purple-400/50 shadow-[0_0_20px_rgba(168,85,247,0.5)]"
      />
      
      {/* Outer Ring */}
      <motion.div
        style={{
          x: cursorX,
          y: cursorY,
          translateX: '-50%',
          translateY: '-50%',
        }}
        animate={{
          rotate: 360,
          scale: [1, 1.1, 1],
        }}
        transition={{
          rotate: { duration: 4, repeat: Infinity, ease: "linear" },
          scale: { duration: 2, repeat: Infinity, ease: "easeInOut" }
        }}
        className="absolute w-12 h-12 rounded-full border border-purple-500/20"
      />

      {/* Particles */}
      {[...Array(6)].map((_, i) => (
        <Particle key={i} mouseX={mouseX} mouseY={mouseY} index={i} />
      ))}
    </div>
  );
};

const Particle = ({ mouseX, mouseY, index }: { mouseX: any, mouseY: any, index: number }) => {
  const particleX = useSpring(mouseX, { damping: 15 + index * 2, stiffness: 100 - index * 5 });
  const particleY = useSpring(mouseY, { damping: 15 + index * 2, stiffness: 100 - index * 5 });

  return (
    <motion.div
      style={{
        x: particleX,
        y: particleY,
        translateX: '-50%',
        translateY: '-50%',
      }}
      animate={{
        scale: [0, 1, 0],
        opacity: [0, 0.6, 0],
      }}
      transition={{
        duration: 1.5 + Math.random(),
        repeat: Infinity,
        delay: index * 0.2,
      }}
      className="absolute w-2 h-2 rounded-full bg-purple-400 blur-[1px]"
    />
  );
};
