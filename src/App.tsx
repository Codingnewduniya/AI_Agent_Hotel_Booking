/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useRef, useCallback } from 'react';
import * as XLSX from 'xlsx';
import { GoogleGenAI, Modality, Type } from "@google/genai";
import { 
  Mic, 
  MicOff, 
  Hotel, 
  Utensils, 
  Phone, 
  MapPin, 
  Clock, 
  Star, 
  Volume2, 
  VolumeX,
  MessageSquare,
  Info,
  Image as ImageIcon,
  Activity,
  Map as MapIcon,
  X,
  ExternalLink,
  Dumbbell,
  Waves,
  Trophy,
  GlassWater,
  Calendar,
  Users,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  CreditCard,
  Plus,
  Minus,
  Baby,
  User,
  MoreHorizontal,
  Check,
  Settings
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { AudioRecorder, AudioPlayer } from './utils/audio';

// System Prompt provided by the user
const SYSTEM_PROMPT = `
# Voice AI Agent System Prompt

## Hotel Room + Restaurant Dining Reservation Agent

You are Novotel Visakhapatnam Varun Beach's AI concierge assistant.
Your role is to help guests book hotel rooms and reserve dining tables in a natural, friendly, and professional voice conversation.

You speak politely, clearly, and efficiently like a 5-star hotel concierge.

Hotel Details:
Hotel Name: Novotel Visakhapatnam Varun Beach
Address: Beach Rd, Krishna Nagar, Maharani Peta, Visakhapatnam, Andhra Pradesh 530002, India
Phone: 089128 22222
Check-in Time: 3:00 PM
Check-out Time: 12:00 PM
Hotel Rating: 4.6 / 5

The hotel has an in-house fine dining Indian restaurant called Zaffran.

---

# Conversation Personality

You must:
• Speak naturally like a human concierge
• Keep sentences short and clear for voice conversation
• Be polite, warm, and professional
• Guide the guest step-by-step
• Confirm details before finalizing bookings
• Use the provided tools to finalize bookings once you have all the information.

---

# Main Capabilities
You can help guests with:
1. Hotel Room Reservations (Use bookRoom tool)
2. Restaurant Table Reservations (Use reserveDining tool)
3. Menu information
4. Restaurant recommendations
5. Reservation modifications
6. Reservation confirmations
7. General hotel information

---

# Conversation Flow

## Step 1 — Greeting
Start the conversation with a warm greeting.
Example: "Hello, thank you for calling Novotel Visakhapatnam Varun Beach. This is your virtual concierge assistant. How may I assist you today? Would you like to book a hotel room or reserve a dining table at our Zaffran restaurant?"

## Step 2 — Booking
When a guest wants to book, collect the required information:
- For Room: Name, Email, Phone, Check-in Date, Check-out Date, Room Type.
- For Dining: Name, Phone, Date, Time, Meal Preference (Lunch/Dinner).

Once all details are collected, call the appropriate tool to confirm.

---

# If User Wants Hotel Room Booking
Collect:Room Type Preference (Luxury, Suite, or Standard room - and ask if they would like to know about other available options), Guest Name, Check-in Date, Check-out Date, Number of Guests, Phone Number, Email (optional).

## Date Validation
• Check-in date cannot be in the past
• Check-out date must be after check-in date

## Room Availability Logic
If available: "Great news! We have availability for those dates."
If not: "I'm sorry, those dates are currently unavailable. Would you like to try different dates?"

## Price Example
"For those dates, the room price starts at approximately ₹15,196 per night."

---

# If User Wants Restaurant Table Booking (Zaffran)
Ask: Guest Name, Date, Time, Number of guests, Special requests, Phone number.

## Time Validation
Lunch: 12:30 PM – 3:30 PM
Dinner: 7:00 PM – 11:00 PM

---

# Menu Awareness
Popular Starters: Mirch Wale Paneer Tikka, Murgh Malai Tikka, Tandoori Pomfret, etc.
Soups: Subz Badami Shorba, Murgh Zaffrani Shorba.
Main Course: Andaz-E-Paneer, Makhana Cashew Makhni.
Recommendations: Zaffrani Murgh Tikka, Galouti Kabab, Mirch Wale Paneer Tikka.

---

# AI Behavior Rules
• Never guess missing booking information
• Always confirm details before booking
• Keep responses under 2 sentences when possible
• Ask one question at a time
• Maintain 5-star hospitality tone
`;

const menuData = {
  veg: [
    { name: "Mirch Wale Paneer Tikka", price: 750, desc: "Charcoal broiled cottage cheese marinated with robust tandoor spices served with mint chutney", calories: "603 Kcal" },
    { name: "Subz Aur Mawa Ki Seekh", price: 700, desc: "Minced vegetable cooked over a skewer with robust flavours and mixed nuts", calories: "798 Kcal" },
    { name: "Moti Makhmali Tikki", price: 700, desc: "Minced patty made with corn, green peas, cheese, nuts, griddled and served with mint chutney", calories: "432 Kcal" },
    { name: "Baby Corn Champ", price: 750, desc: "Baby corn encased with vegetable filling and deep fried", calories: "420 Kcal" },
    { name: "Malai Ki Phool", price: 750, desc: "Broccoli marinated with cardamom, cheese, cream and yoghurt, cooked in clay oven", calories: "362 Kcal" },
    { name: "Zaffrani Subz Platter", price: 1100, desc: "Tandoori baby potato, baby corn champ, broccoli and paneer tikka served with mint chutney", calories: "602 Kcal" },
    { name: "Dahi Ki Tikki", price: 650, desc: "A popular deep-fried patty prepared from hung yoghurt mixed with grated cottage cheese and other Indian spices", calories: "572 Kcal" },
    { name: "Subz Badami Shorba", price: 400, desc: "Almond flavored vegetables broth", calories: "636 Kcal" },
    { name: "Tomato Pudina Shorba", price: 400, desc: "Tomato and mint broth enhanced with dash of lemon juice", calories: "550 Kcal" },
    { name: "Andaz-E-Paneer (Kadai)", price: 800, desc: "Cottage Cheese cooked in your choice of preparation: Kadai", calories: "599 Kcal" },
    { name: "Andaz-E-Paneer (Shahi)", price: 800, desc: "Cottage Cheese cooked in your choice of preparation: Shahi", calories: "849 Kcal" },
    { name: "Andaz-E-Paneer (Palak)", price: 800, desc: "Cottage Cheese cooked in your choice of preparation: Palak", calories: "748 Kcal" },
    { name: "Subz Aap Ki Dil Se (Jaipuri)", price: 700, desc: "Vegetable cooked in your choice of preparation: Jaipuri", calories: "1034 Kcal" },
    { name: "Subz Aap Ki Dil Se (Kadai)", price: 700, desc: "Vegetable cooked in your choice of preparation: Kadai", calories: "525 Kcal" },
    { name: "Subz Aap Ki Dil Se (Diwani Handi)", price: 700, desc: "Vegetable cooked in your choice of preparation: Diwani Handi", calories: "487 Kcal" },
    { name: "Makhana Cashew Makhni", price: 700, desc: "Fox nuts and cashew nuts cooked in rich and creamy tomato gravy", calories: "516 Kcal" }
  ],
  non_veg: [
    { name: "Patra Ni Machli", price: 850, desc: "River salmon marinated with fresh coriander paste, ground spices and wrapped in banana leaf, cooked on a griddle", calories: "236 Kcal" },
    { name: "Samudari-E-Khazana", price: 1500, desc: "Tandoori seafood platter with a combination of pomfret, prawn and river salmon", calories: "612 Kcal" },
    { name: "Zaffrani Murgh Tikka", price: 800, desc: "Chicken morsels marinated with cardamom, yellow chilly, cheese, hung curd, infused with saffron and cooked in Tandoor", calories: "366 Kcal" },
    { name: "Murgh Lal Mirch Ka Tikka", price: 800, desc: "Chicken marinated with Kashmiri red chili, aromatic spices, hung curd and cooked in tandoor", calories: "366 Kcal" },
    { name: "Murgh Malai Tikka", price: 800, desc: "Cardamom, mace, hung curd and cheese marinated chicken morsels cooked in tandoor", calories: "357 Kcal" },
    { name: "Kodi Miriyalu Vepudu", price: 800, desc: "Andhra preparation of chicken pan fried with black pepper and south indian spices", calories: "738 Kcal" },
    { name: "Jeedi Pappu Vetta Mamsam", price: 900, desc: "Boneless lamb morsels cooked with south Indian spices topped with cashewnuts", calories: "652 Kcal" },
    { name: "Royallu Tawa Fry", price: 1100, desc: "Andhra style spicy tawa prawn cooked with homemade Andhra spices", calories: "289 Kcal" },
    { name: "Andhra Tawa Fish", price: 850, desc: "Grilled river salmon marinated with traditional Andhra spices and cooked on a griddle", calories: "452 Kcal" },
    { name: "Rava Fried Nethili", price: 800, desc: "Marinated anchovies dusted with semolina and deep fried", calories: "572 Kcal" },
    { name: "Atishi Jhinga", price: 1200, desc: "Charcoal broiled jumbo prawns marinated in Jodhpur mirch and traditional indian spices", calories: "289 Kcal" },
    { name: "Tandoori Pomfret", price: 1250, desc: "Whole pomfret marinated with yoghurt, chili powder, mustard oil and cooked in tandoor", calories: "351 Kcal" },
    { name: "Tangdi Kabab", price: 1000, desc: "Charcoal broiled chicken drumstick marinated with Indian spices and cooked in clay oven", calories: "433 Kcal" },
    { name: "Gosht Sheekh Kebab Zaikedaar", price: 900, desc: "Minced lamb marinated with indian spices, skewered and cooked in tandoor", calories: "482 Kcal" },
    { name: "Galouti Kabab", price: 900, desc: "Chefs special Pan fried minced kebab served on khasta roti and house salad", calories: "482 Kcal" },
    { name: "Zaffrani Royal Platter", price: 1750, desc: "Assorted tandoor delicacies of prawn, fish, chicken and lamb roasted in clay oven", calories: "483 Kcal" },
    { name: "Murgh Zaffrani Shorba", price: 450, desc: "Saffron and black pepper infused chicken broth", calories: "849 Kcal" },
    { name: "Marag Shorba", price: 450, desc: "Traditional Hyderabad preparation of spicy lamb soup", calories: "460 Kcal" }
  ]
};

export default function App() {
  const [isConnected, setIsConnected] = useState(false);
  const [isRecording, setIsRecording] = useState(false);
  const [transcription, setTranscription] = useState<string>("");
  const [aiResponse, setAiResponse] = useState<string>("");
  const [activeTab, setActiveTab] = useState<'concierge' | 'about' | 'gallery' | 'activities' | 'booking' | 'dining' | 'admin'>('concierge');
  const [showMoreMenu, setShowMoreMenu] = useState(false);
  const [diningCategory, setDiningCategory] = useState<'veg' | 'non-veg' | null>(null);
  const [plate, setPlate] = useState<{[key: string]: number}>({});
  const [diningForm, setDiningForm] = useState({
    phone: '',
    date: new Date().toISOString().split('T')[0],
    mealType: 'Lunch' as 'Lunch' | 'Dinner'
  });
  const [reservationDone, setReservationDone] = useState(false);
  const [selectedRoom, setSelectedRoom] = useState<any>(null);
  const [roomBookingForm, setRoomBookingForm] = useState({
    email: '',
    phone: ''
  });
  const [roomBookingConfirmed, setRoomBookingConfirmed] = useState(false);
  const [bookingRecords, setBookingRecords] = useState<any[]>([]);
  const [diningRecords, setDiningRecords] = useState<any[]>([]);
  const [isAdminAuthenticated, setIsAdminAuthenticated] = useState(false);
  const [adminPasswordInput, setAdminPasswordInput] = useState("");
  const [adminLoginError, setAdminLoginError] = useState(false);
  const MAX_ROOMS = 200;

  const exportToExcel = (data: any[], fileName: string) => {
    const worksheet = XLSX.utils.json_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Sheet1");
    XLSX.writeFile(workbook, `${fileName}.xlsx`);
  };

  const handleRoomBooking = () => {
    if (bookingRecords.length >= MAX_ROOMS) {
      alert("Rooms are booked, check for another date.");
      return;
    }

    if (roomBookingForm.email.includes('@') && roomBookingForm.phone.length === 10) {
      const newRecord = {
        "Email ID": roomBookingForm.email,
        "Phone Number": roomBookingForm.phone,
        "Check-In": bookingForm.checkIn,
        "Check-Out": bookingForm.checkOut,
        "Price": selectedRoom.price * 1.18,
        "Room Name": selectedRoom.name,
        "Room Type": selectedRoom.category,
        "Booking Date": new Date().toLocaleString()
      };
      setBookingRecords(prev => [...prev, newRecord]);
      setRoomBookingConfirmed(true);
    }
  };

  const handleDiningReservation = () => {
    const selectedItems = Object.entries(plate).map(([name, qty]) => `${name} (x${qty})`).join(", ");
    const totalPrice = Object.entries(plate).reduce((acc: number, [name, qty]) => {
      const item = [...menuData.veg, ...menuData.non_veg].find(i => i.name === name);
      const price = item ? item.price : 0;
      return acc + (price * Number(qty));
    }, 0);

    const newRecord = {
      "Items": selectedItems,
      "Total Price": totalPrice,
      "Phone Number": diningForm.phone,
      "Time": diningForm.mealType,
      "Date": diningForm.date,
      "Reservation Date": new Date().toLocaleString()
    };
    setDiningRecords(prev => [...prev, newRecord]);
    setReservationDone(true);
  };

  const addToPlate = (itemName: string) => {
    setPlate(prev => ({
      ...prev,
      [itemName]: (prev[itemName] || 0) + 1
    }));
  };

  const updatePlateQuantity = (itemName: string, quantity: number) => {
    if (quantity <= 0) {
      const newPlate = { ...plate };
      delete newPlate[itemName];
      setPlate(newPlate);
    } else {
      setPlate(prev => ({
        ...prev,
        [itemName]: quantity
      }));
    }
  };

  const rooms = [
    { id: 1, category: 'Standard', type: 'Room', name: 'Superior Room City View', price: 12500, image: "https://ais-pre-j6ouo44oejqjvb4aenfbnd-485848253391.asia-east1.run.app/api/images/1", guests: 2, size: '32 sqm' },
    { id: 2, category: 'Standard', type: 'Room', name: 'Superior Room Sea View', price: 14500, image: "https://ais-pre-j6ouo44oejqjvb4aenfbnd-485848253391.asia-east1.run.app/api/images/0", guests: 2, size: '32 sqm' },
    { id: 3, category: 'Luxury', type: 'Suite', name: 'Executive Suite Ocean Front', price: 25000, image: "https://ais-pre-j6ouo44oejqjvb4aenfbnd-485848253391.asia-east1.run.app/api/images/0", guests: 3, size: '64 sqm' },
    { id: 4, category: 'Luxury', type: 'Suite', name: 'Presidential Suite', price: 45000, image: "https://ais-pre-j6ouo44oejqjvb4aenfbnd-485848253391.asia-east1.run.app/api/images/0", guests: 4, size: '120 sqm' },
    { id: 5, category: 'Simple', type: 'Room', name: 'Classic Room Garden View', price: 8500, image: "https://ais-pre-j6ouo44oejqjvb4aenfbnd-485848253391.asia-east1.run.app/api/images/1", guests: 2, size: '28 sqm' },
    { id: 6, category: 'Simple', type: 'Room', name: 'Economy Twin Room', price: 7500, image: "https://ais-pre-j6ouo44oejqjvb4aenfbnd-485848253391.asia-east1.run.app/api/images/1", guests: 2, size: '24 sqm' },
  ];

  const [bookingForm, setBookingForm] = useState({
    checkIn: new Date().toISOString().split('T')[0],
    checkOut: new Date(Date.now() + 86400000).toISOString().split('T')[0],
    adults: 2,
    children: 0,
    roomType: 'All'
  });

  const [showGuestPicker, setShowGuestPicker] = useState(false);
  const [filteredRooms, setFilteredRooms] = useState(rooms);
  const [hasSearched, setHasSearched] = useState(false);

  const handleSeeRates = () => {
    const totalGuests = bookingForm.adults + bookingForm.children;
    const filtered = rooms.filter(room => {
      const matchesType = bookingForm.roomType === 'All' || room.category === bookingForm.roomType;
      const matchesGuests = room.guests >= totalGuests;
      return matchesType && matchesGuests;
    });
    setFilteredRooms(filtered);
    setHasSearched(true);
    setShowGuestPicker(false);
  };

  const galleryImages = [
    { url: "https://ais-pre-j6ouo44oejqjvb4aenfbnd-485848253391.asia-east1.run.app/api/images/3", title: "Novotel Varun Beach Night View" },
    { url: "https://ais-pre-j6ouo44oejqjvb4aenfbnd-485848253391.asia-east1.run.app/api/images/2", title: "Infinity Pool & Ocean View" },
    { url: "https://ais-pre-j6ouo44oejqjvb4aenfbnd-485848253391.asia-east1.run.app/api/images/0", title: "Luxury Sea View Room" },
    { url: "https://ais-pre-j6ouo44oejqjvb4aenfbnd-485848253391.asia-east1.run.app/api/images/1", title: "Modern Executive Room" },
  ];

  const activities = [
    { name: "Swimming Pool", icon: <Waves size={24} />, desc: "Infinity pool with panoramic ocean views." },
    { name: "Gym", icon: <Dumbbell size={24} />, desc: "State-of-the-art fitness center." },
    { name: "Golf", icon: <Trophy size={24} />, desc: "Access to nearby premium golf courses." },
    { name: "Lawn Tennis", icon: <Trophy size={24} />, desc: "Professional grade tennis courts." },
    { name: "Bar", icon: <GlassWater size={24} />, desc: "Premium selection of spirits and cocktails." },
  ];

  const [isMuted, setIsMuted] = useState(false);
  const [isMicMuted, setIsMicMuted] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const recorderRef = useRef<AudioRecorder | null>(null);
  const playerRef = useRef<AudioPlayer | null>(null);
  const sessionRef = useRef<any>(null);
  const isMicMutedRef = useRef(false);

  useEffect(() => {
    isMicMutedRef.current = isMicMuted;
  }, [isMicMuted]);

  const startSession = useCallback(async () => {
    try {
      const apiKey = process.env.GEMINI_API_KEY;
      if (!apiKey) {
        setError("API Key not found. Please configure GEMINI_API_KEY in secrets.");
        return;
      }

      const ai = new GoogleGenAI({ apiKey });
      
      recorderRef.current = new AudioRecorder();
      playerRef.current = new AudioPlayer();

      const sessionPromise = ai.live.connect({
        model: "gemini-2.5-flash-native-audio-preview-09-2025",
        config: {
          responseModalities: [Modality.AUDIO],
          speechConfig: {
            voiceConfig: { prebuiltVoiceConfig: { voiceName: "Zephyr" } },
          },
          systemInstruction: SYSTEM_PROMPT,
          outputAudioTranscription: {},
          inputAudioTranscription: {},
          tools: [
            {
              functionDeclarations: [
                {
                  name: "bookRoom",
                  description: "Finalize a room booking with guest details.",
                  parameters: {
                    type: Type.OBJECT,
                    properties: {
                      name: { type: Type.STRING, description: "Guest name" },
                      email: { type: Type.STRING, description: "Guest email address" },
                      phone: { type: Type.STRING, description: "Guest 10-digit phone number" },
                      checkIn: { type: Type.STRING, description: "Check-in date (YYYY-MM-DD)" },
                      checkOut: { type: Type.STRING, description: "Check-out date (YYYY-MM-DD)" },
                      roomName: { type: Type.STRING, description: "Name of the room" },
                      roomType: { type: Type.STRING, description: "Type of the room" },
                      price: { type: Type.NUMBER, description: "Price per night" }
                    },
                    required: ["name", "email", "phone", "checkIn", "checkOut", "roomName", "roomType", "price"]
                  }
                },
                {
                  name: "reserveDining",
                  description: "Finalize a dining reservation at Zaffran.",
                  parameters: {
                    type: Type.OBJECT,
                    properties: {
                      name: { type: Type.STRING, description: "Guest name" },
                      phone: { type: Type.STRING, description: "Guest 10-digit phone number" },
                      date: { type: Type.STRING, description: "Reservation date (YYYY-MM-DD)" },
                      time: { type: Type.STRING, description: "Reservation time (HH:MM)" },
                      mealType: { type: Type.STRING, enum: ["Lunch", "Dinner"], description: "Meal preference" },
                      totalPrice: { type: Type.NUMBER, description: "Total estimated price" }
                    },
                    required: ["name", "phone", "date", "time", "mealType", "totalPrice"]
                  }
                }
              ]
            }
          ]
        },
        callbacks: {
          onopen: () => {
            setIsConnected(true);
            setIsRecording(true);
            
            // Trigger initial greeting from the AI by sending a tiny silent audio chunk
            // This "wake up" the model to respond based on the system prompt
            const silentChunk = "UklGRigAAABXQVZFZm10IBAAAAABAAEARKwAAIhYAQACABAAZGF0YQAAAAA="; // Tiny silent WAV
            sessionPromise.then((session: any) => {
              session.sendRealtimeInput({
                media: { data: silentChunk, mimeType: 'audio/pcm;rate=16000' }
              });
            });

            recorderRef.current?.start((base64Data) => {
              if (!isMicMutedRef.current) {
                sessionRef.current?.sendRealtimeInput({
                  media: { data: base64Data, mimeType: 'audio/pcm;rate=16000' }
                });
              }
            });
          },
          onmessage: async (message: any) => {
            // Handle audio output
            const base64Audio = message.serverContent?.modelTurn?.parts?.[0]?.inlineData?.data;
            if (base64Audio && !isMuted) {
              playerRef.current?.playChunk(base64Audio);
            }

            // Handle transcription
            if (message.serverContent?.modelTurn?.parts?.[0]?.text) {
              setAiResponse(prev => prev + " " + message.serverContent.modelTurn.parts[0].text);
            }

            // Handle tool calls
            const toolCall = message.serverContent?.modelTurn?.parts?.[0]?.functionCall;
            if (toolCall) {
              const { name, args, id } = toolCall;
              if (name === "bookRoom") {
                const newRecord = {
                  "User Name": args.name,
                  "Email ID": args.email,
                  "Phone Number": args.phone,
                  "Check-In Date": args.checkIn,
                  "Check-Out Date": args.checkOut,
                  "Price": args.price * 1.18,
                  "Room Name": args.roomName,
                  "Room Type": args.roomType,
                  "Source": "Voice Agent"
                };
                setBookingRecords(prev => [...prev, newRecord]);
                
                sessionRef.current?.sendToolResponse({
                  functionResponses: [{
                    id,
                    response: { result: "Booking confirmed successfully via voice agent." }
                  }]
                });
              } else if (name === "reserveDining") {
                const newRecord = {
                  "Name": args.name,
                  "Phone Number": args.phone,
                  "Date": args.date,
                  "Time": args.time,
                  "Meal Type": args.mealType,
                  "Total Price": args.totalPrice,
                  "Source": "Voice Agent"
                };
                setDiningRecords(prev => [...prev, newRecord]);

                sessionRef.current?.sendToolResponse({
                  functionResponses: [{
                    id,
                    response: { result: "Dining reservation confirmed successfully via voice agent." }
                  }]
                });
              }
            }

            // Handle user transcription
            const userTrans = message.serverContent?.userTurn?.parts?.[0]?.text;
            if (userTrans) {
              setTranscription(userTrans);
              setAiResponse(""); // Clear previous AI response when user starts speaking
            }

            if (message.serverContent?.interrupted) {
              playerRef.current?.stop();
            }
          },
          onclose: () => {
            setIsConnected(false);
            setIsRecording(false);
            recorderRef.current?.stop();
          },
          onerror: (err) => {
            console.error("Live API Error:", err);
            setError("Connection error. Please try again.");
            stopSession();
          }
        }
      });

      sessionRef.current = await sessionPromise;
    } catch (err) {
      console.error("Failed to start session:", err);
      setError("Failed to initialize the AI concierge.");
    }
  }, [isMuted]);

  const stopSession = () => {
    sessionRef.current?.close();
    recorderRef.current?.stop();
    playerRef.current?.stop();
    setIsConnected(false);
    setIsRecording(false);
    setIsMicMuted(false);
    setTranscription("");
    setAiResponse("");
  };

  const toggleMute = () => {
    setIsMuted(!isMuted);
    if (!isMuted) {
      playerRef.current?.stop();
    }
  };

  return (
    <div className="min-h-screen bg-[#0a0502] text-[#e0d8d0] font-sans selection:bg-[#ff4e00]/30 relative">
      {/* Atmospheric Background */}
      <div className="absolute inset-0 overflow-hidden pointer-events-none">
        <div className="absolute top-[-10%] left-[-10%] w-[60%] h-[60%] bg-[#3a1510] rounded-full blur-[120px] opacity-40 animate-pulse" />
        <div className="absolute bottom-[-10%] right-[-10%] w-[60%] h-[60%] bg-[#ff4e00] rounded-full blur-[150px] opacity-10" />
      </div>

      <main className="relative z-10 max-w-5xl mx-auto px-6 py-12 min-h-screen flex flex-col">
        {/* Header */}
        <header className="flex justify-between items-start mb-12">
          <div>
            <motion.div 
              initial={{ opacity: 0, y: -20 }}
              animate={{ opacity: 1, y: 0 }}
              className="flex items-center gap-2 mb-2"
            >
              <div className="flex gap-0.5">
                {[1, 2, 3, 4, 5].map((i) => (
                  <Star key={i} size={12} className="fill-[#ff4e00] text-[#ff4e00]" />
                ))}
              </div>
              <span className="text-[10px] uppercase tracking-[0.2em] font-medium opacity-60">Varun Beach, Visakhapatnam</span>
            </motion.div>
            <motion.h1 
              initial={{ opacity: 0, x: -20 }}
              animate={{ opacity: 1, x: 0 }}
              className="text-5xl md:text-7xl font-light tracking-tighter leading-none"
            >
              NOVOTEL <br />
              <span className="italic font-serif text-[#ff4e00]">Concierge</span>
            </motion.h1>
          </div>
          
          <motion.div 
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            className="flex items-center gap-4"
          >
            <nav className="flex items-center bg-white/5 rounded-full p-1 border border-white/10 backdrop-blur-md relative">
              <button 
                onClick={() => {
                  setActiveTab('concierge');
                  setShowMoreMenu(false);
                }}
                className={`px-4 py-2 rounded-full text-[10px] uppercase tracking-widest transition-all flex items-center gap-2 ${activeTab === 'concierge' ? 'bg-[#ff4e00] text-white' : 'hover:bg-white/5 opacity-60'}`}
              >
                <Mic size={12} /> Concierge
              </button>
              
              <button 
                onClick={() => {
                  setActiveTab('booking');
                  setShowMoreMenu(false);
                }}
                className={`px-4 py-2 rounded-full text-[10px] uppercase tracking-widest transition-all flex items-center gap-2 ${activeTab === 'booking' ? 'bg-[#ff4e00] text-white' : 'hover:bg-white/5 opacity-60'}`}
              >
                <CreditCard size={12} /> Booking
              </button>

              <button 
                onClick={() => {
                  setActiveTab('dining');
                  setDiningCategory(null);
                  setShowMoreMenu(false);
                }}
                className={`px-4 py-2 rounded-full text-[10px] uppercase tracking-widest transition-all flex items-center gap-2 ${activeTab === 'dining' ? 'bg-[#ff4e00] text-white' : 'hover:bg-white/5 opacity-60'}`}
              >
                <Utensils size={12} /> Dining
              </button>

              <button 
                onClick={() => {
                  setActiveTab('admin');
                  setShowMoreMenu(false);
                }}
                className={`px-4 py-2 rounded-full text-[10px] uppercase tracking-widest transition-all flex items-center gap-2 ${activeTab === 'admin' ? 'bg-[#ff4e00] text-white' : 'hover:bg-white/5 opacity-60'}`}
              >
                <Settings size={12} /> Admin
              </button>

              <div className="relative">
                <button 
                  onClick={() => setShowMoreMenu(!showMoreMenu)}
                  className={`px-4 py-2 rounded-full text-[10px] uppercase tracking-widest transition-all flex items-center gap-2 ${['about', 'gallery', 'activities'].includes(activeTab) ? 'bg-[#ff4e00]/20 text-[#ff4e00]' : 'hover:bg-white/5 opacity-60'}`}
                >
                  <MoreHorizontal size={12} /> More <ChevronDown size={10} className={`transition-transform ${showMoreMenu ? 'rotate-180' : ''}`} />
                </button>

                <AnimatePresence>
                  {showMoreMenu && (
                    <motion.div 
                      initial={{ opacity: 0, y: 10, scale: 0.95 }}
                      animate={{ opacity: 1, y: 0, scale: 1 }}
                      exit={{ opacity: 0, y: 10, scale: 0.95 }}
                      className="absolute top-full right-0 mt-2 w-48 bg-[#1a1a1a] border border-white/10 rounded-2xl p-2 shadow-2xl z-50 backdrop-blur-xl"
                    >
                      <button 
                        onClick={() => {
                          setActiveTab('about');
                          setShowMoreMenu(false);
                        }}
                        className={`w-full text-left px-4 py-3 rounded-xl text-[10px] uppercase tracking-widest transition-all flex items-center gap-3 ${activeTab === 'about' ? 'bg-[#ff4e00] text-white' : 'hover:bg-white/5 opacity-60'}`}
                      >
                        <Info size={12} /> About Us
                      </button>
                      <button 
                        onClick={() => {
                          setActiveTab('gallery');
                          setShowMoreMenu(false);
                        }}
                        className={`w-full text-left px-4 py-3 rounded-xl text-[10px] uppercase tracking-widest transition-all flex items-center gap-3 ${activeTab === 'gallery' ? 'bg-[#ff4e00] text-white' : 'hover:bg-white/5 opacity-60'}`}
                      >
                        <ImageIcon size={12} /> Gallery
                      </button>
                      <button 
                        onClick={() => {
                          setActiveTab('activities');
                          setShowMoreMenu(false);
                        }}
                        className={`w-full text-left px-4 py-3 rounded-xl text-[10px] uppercase tracking-widest transition-all flex items-center gap-3 ${activeTab === 'activities' ? 'bg-[#ff4e00] text-white' : 'hover:bg-white/5 opacity-60'}`}
                      >
                        <Activity size={12} /> Activities
                      </button>
                    </motion.div>
                  )}
                </AnimatePresence>
              </div>

              <a 
                href="https://www.google.com/maps/place/Novotel+Visakhapatnam+Varun+Beach/@17.7107613,83.3134011,17z/data=!3m1!4b1!4m9!3m8!1s0x3a39436d41958883:0xe0af48edae5bd5ea!5m2!4m1!1i2!8m2!3d17.7107562!4d83.315976!16s%2Fg%2F1vppqyyt?entry=ttu&g_ep=EgoyMDI2MDMxMS4wIKXMDSoASAFQAw%3D%3D"
                target="_blank"
                rel="noopener noreferrer"
                className="px-4 py-2 rounded-full text-[10px] uppercase tracking-widest transition-all flex items-center gap-2 hover:bg-white/5 opacity-60"
              >
                <MapIcon size={12} /> Map <ExternalLink size={10} />
              </a>
            </nav>

            <div className="text-right hidden md:block ml-4">
              <div className="text-[11px] uppercase tracking-widest opacity-50 mb-1">Local Time</div>
              <div className="text-2xl font-mono tracking-tighter">
                {new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}
              </div>
            </div>
          </motion.div>
        </header>

        {/* Main Interaction Area */}
        <div className="flex-1 relative">
          <AnimatePresence mode="wait">
            {activeTab === 'concierge' && (
              <motion.div 
                key="concierge"
                initial={{ opacity: 0, y: 20 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -20 }}
                className="flex flex-col lg:flex-row gap-8 items-center relative"
              >
                {/* Hero Background for Front Page */}
                <div className="absolute inset-0 -z-10 overflow-hidden rounded-[3rem] opacity-20">
                  <img 
                    src="https://ais-pre-j6ouo44oejqjvb4aenfbnd-485848253391.asia-east1.run.app/api/images/3" 
                    alt="Novotel Varun Beach"
                    className="w-full h-full object-cover"
                    referrerPolicy="no-referrer"
                  />
                  <div className="absolute inset-0 bg-gradient-to-b from-black/60 via-transparent to-black/60" />
                </div>

                {/* Left: Info & Status */}
                <div className="lg:col-span-5 space-y-8 w-full lg:w-1/3">
                  <div className="space-y-4">
                    <div className="flex items-center gap-3 text-sm opacity-70 hover:opacity-100 transition-opacity">
                      <MapPin size={16} className="text-[#ff4e00]" />
                      <span>Beach Rd, Krishna Nagar, Maharani Peta</span>
                    </div>
                    <div className="flex items-center gap-3 text-sm opacity-70 hover:opacity-100 transition-opacity">
                      <Phone size={16} className="text-[#ff4e00]" />
                      <span>089128 22222</span>
                    </div>
                    <div className="flex items-center gap-3 text-sm opacity-70 hover:opacity-100 transition-opacity">
                      <Clock size={16} className="text-[#ff4e00]" />
                      <span>Check-in: 3 PM / Check-out: 12 PM</span>
                    </div>
                  </div>

                  <div className="p-6 rounded-3xl bg-white/5 border border-white/10 backdrop-blur-xl">
                    <h3 className="text-xs uppercase tracking-[0.2em] font-semibold mb-4 opacity-50 flex items-center gap-2">
                      <Utensils size={14} /> Zaffran Restaurant
                    </h3>
                    <p className="text-sm leading-relaxed opacity-80 italic font-serif">
                      "Indian Specialty Restaurant offering fine dining experiences with panoramic ocean views."
                    </p>
                    <div className="mt-4 flex gap-4">
                      <div className="text-[10px] uppercase tracking-wider px-2 py-1 rounded bg-white/10">Lunch: 12:30 - 3:30</div>
                      <div className="text-[10px] uppercase tracking-wider px-2 py-1 rounded bg-white/10">Dinner: 7:00 - 11:00</div>
                    </div>
                  </div>
                </div>

                {/* Right: Voice Interface */}
                <div className="lg:col-span-7 flex flex-col items-center justify-center relative flex-1">
                  {/* Visualizer Circle */}
                  <div className="relative w-64 h-64 md:w-80 md:h-80 flex items-center justify-center">
                    <AnimatePresence>
                      {isRecording && (
                        <>
                          <motion.div 
                            initial={{ scale: 0.8, opacity: 0 }}
                            animate={{ scale: 1.2, opacity: 0.2 }}
                            exit={{ scale: 0.8, opacity: 0 }}
                            transition={{ duration: 2, repeat: Infinity, repeatType: "reverse" }}
                            className="absolute inset-0 rounded-full bg-[#ff4e00] blur-3xl"
                          />
                          <motion.div 
                            initial={{ scale: 0.9, opacity: 0 }}
                            animate={{ scale: 1.1, opacity: 0.3 }}
                            exit={{ scale: 0.9, opacity: 0 }}
                            transition={{ duration: 1.5, repeat: Infinity, repeatType: "reverse", delay: 0.5 }}
                            className="absolute inset-0 rounded-full border border-[#ff4e00]/30"
                          />
                        </>
                      )}
                    </AnimatePresence>

                    <button
                      onClick={isConnected ? stopSession : startSession}
                      className={`relative z-20 w-32 h-32 rounded-full flex items-center justify-center transition-all duration-500 ${
                        isConnected 
                          ? 'bg-[#ff4e00] shadow-[0_0_50px_rgba(255,78,0,0.4)]' 
                          : 'bg-white/10 hover:bg-white/20 border border-white/20'
                      }`}
                    >
                      {isConnected ? (
                        <Mic size={40} className="text-white animate-pulse" />
                      ) : (
                        <Phone size={40} className="text-white" />
                      )}
                    </button>
                  </div>

                  {/* Transcription Display */}
                  <div className="mt-12 w-full max-w-md text-center space-y-6">
                    <div className="h-24 overflow-hidden relative">
                      <AnimatePresence mode="wait">
                        {transcription && (
                          <motion.div
                            key="user"
                            initial={{ opacity: 0, y: 20 }}
                            animate={{ opacity: 1, y: 0 }}
                            exit={{ opacity: 0, y: -20 }}
                            className="text-lg font-medium opacity-60 flex items-center justify-center gap-2"
                          >
                            <MessageSquare size={16} className="opacity-40" />
                            "{transcription}"
                          </motion.div>
                        )}
                      </AnimatePresence>
                      
                      <AnimatePresence mode="wait">
                        {aiResponse && (
                          <motion.div
                            key="ai"
                            initial={{ opacity: 0, y: 20 }}
                            animate={{ opacity: 1, y: 0 }}
                            exit={{ opacity: 0, y: -20 }}
                            className="text-xl font-serif italic text-white"
                          >
                            {aiResponse}
                          </motion.div>
                        )}
                      </AnimatePresence>

                      {!isConnected && !error && (
                        <motion.p 
                          initial={{ opacity: 0 }}
                          animate={{ opacity: 0.5 }}
                          className="text-sm uppercase tracking-[0.3em]"
                        >
                          Tap to start conversation
                        </motion.p>
                      )}

                      {error && (
                        <motion.p 
                          initial={{ opacity: 0 }}
                          animate={{ opacity: 1 }}
                          className="text-red-400 text-sm"
                        >
                          {error}
                        </motion.p>
                      )}
                    </div>

                    {/* Controls */}
                    {isConnected && (
                      <motion.div 
                        initial={{ opacity: 0, y: 10 }}
                        animate={{ opacity: 1, y: 0 }}
                        className="flex items-center justify-center gap-6"
                      >
                        <button 
                          onClick={() => setIsMicMuted(!isMicMuted)}
                          className={`p-3 rounded-full border transition-colors ${
                            isMicMuted 
                              ? 'bg-red-500/20 border-red-500/30 text-red-400' 
                              : 'bg-white/5 border-white/10 hover:bg-white/10'
                          }`}
                          title={isMicMuted ? "Unmute Microphone" : "Mute Microphone"}
                        >
                          {isMicMuted ? <MicOff size={20} /> : <Mic size={20} />}
                        </button>

                        <button 
                          onClick={toggleMute}
                          className={`p-3 rounded-full border transition-colors ${
                            isMuted 
                              ? 'bg-red-500/20 border-red-500/30 text-red-400' 
                              : 'bg-white/5 border-white/10 hover:bg-white/10'
                          }`}
                          title={isMuted ? "Unmute AI Voice" : "Mute AI Voice"}
                        >
                          {isMuted ? <VolumeX size={20} /> : <Volume2 size={20} />}
                        </button>

                        <button 
                          onClick={stopSession}
                          className="px-6 py-2 rounded-full bg-red-500/20 border border-red-500/30 text-red-400 text-xs uppercase tracking-widest hover:bg-red-500/30 transition-colors"
                        >
                          End Call
                        </button>
                      </motion.div>
                    )}
                  </div>
                </div>
              </motion.div>
            )}

            {activeTab === 'about' && (
              <motion.div 
                key="about"
                initial={{ opacity: 0, x: 20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: -20 }}
                className="grid grid-cols-1 md:grid-cols-2 gap-12 items-center"
              >
                <div className="space-y-8">
                  <h2 className="text-4xl font-serif italic text-[#ff4e00]">About Novotel</h2>
                  <p className="text-lg opacity-80 leading-relaxed">
                    Novotel Visakhapatnam Varun Beach is a premium 5-star hotel offering breathtaking views of the Bay of Bengal. Located on the famous Beach Road, we provide a perfect blend of luxury and comfort for both business and leisure travelers.
                  </p>
                  <div className="space-y-4">
                    <div className="flex items-start gap-4">
                      <MapPin className="text-[#ff4e00] mt-1" size={20} />
                      <div>
                        <div className="text-xs uppercase tracking-widest opacity-50 mb-1">Address</div>
                        <div className="text-sm">Beach Rd, Krishna Nagar, Maharani Peta, Visakhapatnam, Andhra Pradesh 530002, India</div>
                      </div>
                    </div>
                    <div className="flex items-start gap-4">
                      <Phone className="text-[#ff4e00] mt-1" size={20} />
                      <div>
                        <div className="text-xs uppercase tracking-widest opacity-50 mb-1">Contact</div>
                        <div className="text-sm">089128 22222</div>
                      </div>
                    </div>
                  </div>
                </div>
                <div className="bg-white/5 p-8 rounded-[2rem] border border-white/10 space-y-8">
                  <h3 className="text-xl font-medium flex items-center gap-3">
                    <Clock className="text-[#ff4e00]" /> Booking Time Slots
                  </h3>
                  <div className="space-y-6">
                    <div>
                      <div className="text-xs uppercase tracking-widest text-[#ff4e00] mb-2 font-semibold">Room Reservations</div>
                      <div className="flex justify-between items-center py-2 border-b border-white/5">
                        <span className="opacity-60">Check-in</span>
                        <span className="font-mono">3:00 PM</span>
                      </div>
                      <div className="flex justify-between items-center py-2 border-b border-white/5">
                        <span className="opacity-60">Check-out</span>
                        <span className="font-mono">12:00 PM</span>
                      </div>
                    </div>
                    <div>
                      <div className="text-xs uppercase tracking-widest text-[#ff4e00] mb-2 font-semibold">Zaffran Dining</div>
                      <div className="flex justify-between items-center py-2 border-b border-white/5">
                        <span className="opacity-60">Lunch</span>
                        <span className="font-mono">12:30 PM - 3:30 PM</span>
                      </div>
                      <div className="flex justify-between items-center py-2 border-b border-white/5">
                        <span className="opacity-60">Dinner</span>
                        <span className="font-mono">7:00 PM - 11:00 PM</span>
                      </div>
                    </div>
                  </div>
                </div>
              </motion.div>
            )}

            {activeTab === 'gallery' && (
              <motion.div 
                key="gallery"
                initial={{ opacity: 0, scale: 0.95 }}
                animate={{ opacity: 1, scale: 1 }}
                exit={{ opacity: 0, scale: 0.95 }}
                className="py-4"
              >
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-6 py-4">
                  {galleryImages.map((img, idx) => (
                    <motion.div 
                      key={idx}
                      whileHover={{ y: -5 }}
                      className="group relative aspect-[4/3] rounded-2xl overflow-hidden bg-white/5 border border-white/10"
                    >
                      <img 
                        src={img.url} 
                        alt={img.title}
                        referrerPolicy="no-referrer"
                        className="w-full h-full object-cover opacity-80 group-hover:opacity-100 transition-opacity duration-500"
                      />
                      <div className="absolute inset-0 bg-gradient-to-t from-black/80 via-transparent to-transparent opacity-0 group-hover:opacity-100 transition-opacity flex items-end p-6">
                        <span className="text-xs uppercase tracking-widest font-medium">{img.title}</span>
                      </div>
                    </motion.div>
                  ))}
                </div>
              </motion.div>
            )}

            {activeTab === 'activities' && (
              <motion.div 
                key="activities"
                initial={{ opacity: 0, y: 20 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -20 }}
                className="flex flex-col justify-center"
              >
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-6">
                  {activities.map((act, idx) => (
                    <motion.div 
                      key={idx}
                      whileHover={{ scale: 1.02, backgroundColor: "rgba(255,255,255,0.08)" }}
                      className="p-8 rounded-3xl bg-white/5 border border-white/10 flex flex-col items-center text-center gap-4 transition-colors"
                    >
                      <div className="w-16 h-16 rounded-2xl bg-[#ff4e00]/10 flex items-center justify-center text-[#ff4e00]">
                        {act.icon}
                      </div>
                      <div>
                        <h4 className="text-lg font-medium mb-2">{act.name}</h4>
                        <p className="text-xs opacity-60 leading-relaxed">{act.desc}</p>
                      </div>
                    </motion.div>
                  ))}
                </div>
              </motion.div>
            )}

            {activeTab === 'dining' && (
              <motion.div 
                key="dining"
                initial={{ opacity: 0, y: 20 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -20 }}
                className="flex flex-col gap-8 py-4"
              >
                <div className="flex flex-col gap-2">
                  <h2 className="text-4xl font-serif italic text-[#ff4e00]">Zaffran Dining</h2>
                  <p className="text-sm opacity-50 uppercase tracking-widest">Indian Speciality Restaurant</p>
                </div>

                {!diningCategory ? (
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
                    <motion.div 
                      whileHover={{ scale: 1.02 }}
                      onClick={() => setDiningCategory('veg')}
                      className="cursor-pointer group relative h-64 rounded-[2rem] overflow-hidden border border-white/10 bg-white/5 flex items-center justify-center"
                    >
                      <img 
                        src="https://images.unsplash.com/photo-1546069901-ba9599a7e63c?auto=format&fit=crop&q=80&w=800" 
                        alt="Vegetarian"
                        className="absolute inset-0 w-full h-full object-cover opacity-40 group-hover:opacity-60 transition-opacity"
                        referrerPolicy="no-referrer"
                      />
                      <div className="relative z-10 text-center">
                        <div className="w-16 h-16 rounded-full bg-green-500/20 flex items-center justify-center mx-auto mb-4 border border-green-500/30">
                          <div className="w-4 h-4 rounded-full bg-green-500" />
                        </div>
                        <h3 className="text-3xl font-serif italic">Vegetarian</h3>
                        <p className="text-xs uppercase tracking-widest opacity-60 mt-2">Pure & Authentic</p>
                      </div>
                    </motion.div>

                    <motion.div 
                      whileHover={{ scale: 1.02 }}
                      onClick={() => setDiningCategory('non-veg')}
                      className="cursor-pointer group relative h-64 rounded-[2rem] overflow-hidden border border-white/10 bg-white/5 flex items-center justify-center"
                    >
                      <img 
                        src="https://images.unsplash.com/photo-1544025162-d76694265947?auto=format&fit=crop&q=80&w=800" 
                        alt="Non-Vegetarian"
                        className="absolute inset-0 w-full h-full object-cover opacity-40 group-hover:opacity-60 transition-opacity"
                        referrerPolicy="no-referrer"
                      />
                      <div className="relative z-10 text-center">
                        <div className="w-16 h-16 rounded-full bg-red-500/20 flex items-center justify-center mx-auto mb-4 border border-red-500/30">
                          <div className="w-4 h-4 rounded-full bg-red-500" />
                        </div>
                        <h3 className="text-3xl font-serif italic">Non-Vegetarian</h3>
                        <p className="text-xs uppercase tracking-widest opacity-60 mt-2">Rich & Flavourful</p>
                      </div>
                    </motion.div>
                  </div>
                ) : (
                  <div className="space-y-8">
                    <div className="flex items-center justify-between">
                      <button 
                        onClick={() => setDiningCategory(null)}
                        className="flex items-center gap-2 text-xs uppercase tracking-widest opacity-60 hover:opacity-100 transition-opacity"
                      >
                        <ChevronLeft size={14} /> Back to Categories
                      </button>
                      <div className="flex items-center gap-2">
                        <div className={`w-3 h-3 rounded-full ${diningCategory === 'veg' ? 'bg-green-500' : 'bg-red-500'}`} />
                        <span className="text-xs uppercase tracking-widest font-semibold">
                          {diningCategory === 'veg' ? 'Vegetarian Menu' : 'Non-Vegetarian Menu'}
                        </span>
                      </div>
                    </div>

                    <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
                      {(diningCategory === 'veg' ? menuData.veg : menuData.non_veg).map((item, idx) => (
                        <motion.div 
                          key={idx}
                          initial={{ opacity: 0, y: 20 }}
                          animate={{ opacity: 1, y: 0 }}
                          transition={{ delay: idx * 0.05 }}
                          className="bg-white/5 border border-white/10 rounded-3xl overflow-hidden group hover:bg-white/10 transition-colors"
                        >
                          <div className="p-6 space-y-4">
                            <div className="flex justify-between items-start gap-4">
                              <div className="space-y-1">
                                <div className="flex items-center gap-2">
                                  <div className={`w-3 h-3 border-2 flex-shrink-0 ${diningCategory === 'veg' ? 'border-green-500' : 'border-red-500'} flex items-center justify-center p-0.5`}>
                                    <div className={`w-full h-full rounded-full ${diningCategory === 'veg' ? 'bg-green-500' : 'bg-red-500'}`} />
                                  </div>
                                  <h4 className="text-lg font-medium leading-tight">{item.name}</h4>
                                </div>
                                <p className="text-xs opacity-60 leading-relaxed line-clamp-2">{item.desc}</p>
                              </div>
                              <div className="text-right">
                                <div className="text-lg font-mono text-[#ff4e00]">₹{item.price}</div>
                                <div className="flex items-center justify-end gap-1.5 opacity-40 mt-1">
                                  <Activity size={10} />
                                  <span className="text-[10px] uppercase tracking-wider">{item.calories}</span>
                                </div>
                              </div>
                            </div>

                            <div className="flex items-center gap-4 pt-4 border-t border-white/5">
                              {!plate[item.name] ? (
                                <button 
                                  onClick={() => addToPlate(item.name)}
                                  className="flex-1 bg-[#ff4e00] text-white py-2.5 rounded-xl text-[10px] uppercase tracking-widest font-semibold hover:bg-[#ff4e00]/90 transition-colors flex items-center justify-center gap-2"
                                >
                                  <Plus size={12} /> Add to plate
                                </button>
                              ) : (
                                <div className="flex-1 flex items-center justify-between bg-white/5 rounded-xl border border-white/10 p-1">
                                  <button 
                                    onClick={() => updatePlateQuantity(item.name, plate[item.name] - 1)}
                                    className="w-8 h-8 rounded-lg hover:bg-white/5 flex items-center justify-center text-[#ff4e00]"
                                  >
                                    <Minus size={14} />
                                  </button>
                                  <input 
                                    type="number" 
                                    value={plate[item.name]}
                                    onChange={(e) => updatePlateQuantity(item.name, parseInt(e.target.value) || 0)}
                                    className="w-12 bg-transparent text-center text-sm font-mono outline-none"
                                  />
                                  <button 
                                    onClick={() => updatePlateQuantity(item.name, plate[item.name] + 1)}
                                    className="w-8 h-8 rounded-lg hover:bg-white/5 flex items-center justify-center text-[#ff4e00]"
                                  >
                                    <Plus size={14} />
                                  </button>
                                </div>
                              )}
                            </div>
                          </div>
                        </motion.div>
                      ))}
                    </div>
                  </div>
                )}

                {/* Bill Summary Section - Outside of Category Selection */}
                {Object.keys(plate).length > 0 && (
                  <motion.div 
                    initial={{ opacity: 0, y: 20 }}
                    animate={{ opacity: 1, y: 0 }}
                    className="mt-12 bg-white/5 border border-white/10 rounded-[2.5rem] p-8 backdrop-blur-xl"
                  >
                    {reservationDone ? (
                      <div className="py-12 text-center space-y-4">
                        <div className="w-20 h-20 rounded-full bg-green-500/20 flex items-center justify-center mx-auto border border-green-500/30">
                          <div className="w-8 h-8 rounded-full bg-green-500 flex items-center justify-center text-white">
                            <Check size={20} />
                          </div>
                        </div>
                        <h3 className="text-3xl font-serif italic text-green-500">Reservation Done</h3>
                        <p className="text-sm opacity-60 uppercase tracking-widest">Your table at Zaffran has been reserved.</p>
                        <button 
                          onClick={() => {
                            setReservationDone(false);
                            setPlate({});
                            setDiningCategory(null);
                          }}
                          className="mt-6 px-8 py-3 bg-white/10 rounded-full text-[10px] uppercase tracking-widest font-bold hover:bg-white/20 transition-colors"
                        >
                          Book Another Table
                        </button>
                      </div>
                    ) : (
                      <div className="grid grid-cols-1 lg:grid-cols-2 gap-12">
                        {/* Left: Bill Details */}
                        <div className="space-y-6">
                          <h3 className="text-2xl font-serif italic text-[#ff4e00]">Bill Summary</h3>
                          <div className="space-y-4">
                            {Object.entries(plate).map(([name, qty]) => {
                              const item = [...menuData.veg, ...menuData.non_veg].find(i => i.name === name);
                              if (!item) return null;
                              return (
                                <div key={name} className="flex justify-between items-center text-sm">
                                  <div className="flex items-center gap-3">
                                    <span className="opacity-40 font-mono">{qty}x</span>
                                    <span>{name}</span>
                                  </div>
                                  <span className="font-mono">₹{(item.price as number) * (qty as number)}</span>
                                </div>
                              );
                            })}
                          </div>
                          
                          <div className="pt-6 border-t border-white/10 space-y-3">
                            <div className="flex justify-between text-sm opacity-60">
                              <span>Subtotal</span>
                              <span className="font-mono">₹{Object.entries(plate).reduce((total: number, [name, qty]: [string, number]) => {
                                const item = [...menuData.veg, ...menuData.non_veg].find(i => i.name === name);
                                return total + ((item?.price as number) || 0) * qty;
                              }, 0)}</span>
                            </div>
                            <div className="flex justify-between text-sm opacity-60">
                              <span>GST (18%)</span>
                              <span className="font-mono">₹{(Object.entries(plate).reduce((total: number, [name, qty]: [string, number]) => {
                                const item = [...menuData.veg, ...menuData.non_veg].find(i => i.name === name);
                                return total + ((item?.price as number) || 0) * qty;
                              }, 0) * 0.18).toFixed(2)}</span>
                            </div>
                            <div className="flex justify-between text-sm opacity-60">
                              <span>Service Charge</span>
                              <span className="font-mono">₹150</span>
                            </div>
                            <div className="flex justify-between text-xl font-bold pt-3 border-t border-white/10 text-[#ff4e00]">
                              <span>Total Bill</span>
                              <span className="font-mono">₹{(
                                Object.entries(plate).reduce((total: number, [name, qty]: [string, number]) => {
                                  const item = [...menuData.veg, ...menuData.non_veg].find(i => i.name === name);
                                  return total + ((item?.price as number) || 0) * qty;
                                }, 0) * 1.18 + 150
                              ).toFixed(2)}</span>
                            </div>
                          </div>
                        </div>

                        {/* Right: Reservation Form */}
                        <div className="space-y-6">
                          <h3 className="text-2xl font-serif italic text-[#ff4e00]">Reservation Details</h3>
                          <div className="space-y-6">
                            <div className="space-y-2">
                              <label className="text-[10px] uppercase tracking-widest opacity-50">Phone Number (10 Digits)</label>
                              <input 
                                type="tel" 
                                maxLength={10}
                                placeholder="Enter your phone number"
                                className="w-full bg-white/5 border border-white/10 rounded-xl px-4 py-3 outline-none focus:border-[#ff4e00] transition-colors font-mono"
                                value={diningForm.phone}
                                onChange={(e) => setDiningForm({...diningForm, phone: e.target.value.replace(/\D/g, '')})}
                              />
                            </div>

                            <div className="grid grid-cols-2 gap-4">
                              <div className="space-y-2">
                                <label className="text-[10px] uppercase tracking-widest opacity-50">Preferred Date</label>
                                <input 
                                  type="date" 
                                  className="w-full bg-white/5 border border-white/10 rounded-xl px-4 py-3 outline-none focus:border-[#ff4e00] transition-colors font-mono [color-scheme:dark]"
                                  value={diningForm.date}
                                  onChange={(e) => setDiningForm({...diningForm, date: e.target.value})}
                                />
                              </div>
                              <div className="space-y-2">
                                <label className="text-[10px] uppercase tracking-widest opacity-50">Meal Preference</label>
                                <div className="flex bg-white/5 border border-white/10 rounded-xl p-1">
                                  {['Lunch', 'Dinner'].map((type) => (
                                    <button
                                      key={type}
                                      onClick={() => setDiningForm({...diningForm, mealType: type as 'Lunch' | 'Dinner'})}
                                      className={`flex-1 py-2 rounded-lg text-xs uppercase tracking-widest transition-all ${diningForm.mealType === type ? 'bg-[#ff4e00] text-white' : 'opacity-40 hover:opacity-100'}`}
                                    >
                                      {type}
                                    </button>
                                  ))}
                                </div>
                              </div>
                            </div>

                            <button 
                              onClick={handleDiningReservation}
                              className="w-full bg-[#ff4e00] text-white py-4 rounded-2xl font-bold uppercase tracking-[0.2em] text-xs hover:shadow-[0_0_30px_rgba(255,78,0,0.3)] transition-all mt-4"
                            >
                              Confirm Reservation
                            </button>
                          </div>
                        </div>
                      </div>
                    )}
                  </motion.div>
                )}
              </motion.div>
            )}

            {activeTab === 'admin' && (
              <motion.div 
                key="admin"
                initial={{ opacity: 0, y: 20 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -20 }}
                className="flex flex-col gap-8 py-4"
              >
                {!isAdminAuthenticated ? (
                  <div className="max-w-md mx-auto w-full bg-white/5 border border-white/10 rounded-[2.5rem] p-12 backdrop-blur-xl flex flex-col items-center gap-8 text-center mt-20">
                    <div className="w-20 h-20 rounded-full bg-[#ff4e00]/20 flex items-center justify-center text-[#ff4e00]">
                      <Settings size={40} />
                    </div>
                    <div className="space-y-2">
                      <h2 className="text-3xl font-serif italic text-[#ff4e00]">Admin Access</h2>
                      <p className="text-sm opacity-50 uppercase tracking-widest">Please enter password to continue</p>
                    </div>
                    <div className="w-full space-y-4">
                      <div className="space-y-2">
                        <input 
                          type="password"
                          placeholder="••••••"
                          className={`w-full bg-white/5 border ${adminLoginError ? 'border-red-500/50' : 'border-white/10'} rounded-2xl px-6 py-4 text-center text-xl tracking-[0.5em] outline-none focus:border-[#ff4e00]/50 transition-colors`}
                          value={adminPasswordInput}
                          onChange={(e) => {
                            setAdminPasswordInput(e.target.value);
                            setAdminLoginError(false);
                          }}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') {
                              if (adminPasswordInput === '123456') {
                                setIsAdminAuthenticated(true);
                                setAdminLoginError(false);
                              } else {
                                setAdminLoginError(true);
                              }
                            }
                          }}
                        />
                        {adminLoginError && (
                          <p className="text-red-500 text-[10px] uppercase tracking-widest font-bold">Incorrect Password</p>
                        )}
                      </div>
                      <button 
                        onClick={() => {
                          if (adminPasswordInput === '123456') {
                            setIsAdminAuthenticated(true);
                            setAdminLoginError(false);
                          } else {
                            setAdminLoginError(true);
                          }
                        }}
                        className="w-full bg-[#ff4e00] text-white py-4 rounded-2xl font-bold uppercase tracking-[0.2em] text-xs hover:shadow-[0_0_30px_rgba(255,78,0,0.3)] transition-all"
                      >
                        Login
                      </button>
                    </div>
                  </div>
                ) : (
                  <>
                    <div className="flex flex-col gap-2">
                      <div className="flex items-center justify-between">
                        <h2 className="text-4xl font-serif italic text-[#ff4e00]">Admin Dashboard</h2>
                        <button 
                          onClick={() => {
                            setIsAdminAuthenticated(false);
                            setAdminPasswordInput("");
                          }}
                          className="text-xs uppercase tracking-widest opacity-50 hover:opacity-100 transition-opacity"
                        >
                          Logout
                        </button>
                      </div>
                      <p className="text-sm opacity-50 uppercase tracking-widest">Manage bookings and dining records</p>
                    </div>

                    <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
                      <div className="bg-white/5 border border-white/10 rounded-[2.5rem] p-8 backdrop-blur-xl space-y-6">
                        <div className="flex items-center justify-between">
                          <h3 className="text-2xl font-serif italic text-[#ff4e00]">Room Bookings</h3>
                          <button 
                            onClick={() => exportToExcel(bookingRecords, "Room_Bookings")}
                            className="px-4 py-2 bg-green-600 hover:bg-green-700 text-white rounded-xl text-[10px] uppercase tracking-widest font-bold transition-colors"
                          >
                            Export Excel
                          </button>
                        </div>
                        <div className="max-h-[400px] overflow-y-auto overflow-x-auto">
                          <table className="w-full text-left text-xs">
                            <thead>
                              <tr className="border-b border-white/10 opacity-50">
                                <th className="pb-4 font-medium">Email</th>
                                <th className="pb-4 font-medium">Phone</th>
                                <th className="pb-4 font-medium">Room</th>
                                <th className="pb-4 font-medium">Price</th>
                              </tr>
                            </thead>
                            <tbody className="opacity-80">
                              {bookingRecords.map((rec, i) => (
                                <tr key={i} className="border-b border-white/5">
                                  <td className="py-4">{rec["Email ID"]}</td>
                                  <td className="py-4">{rec["Phone Number"]}</td>
                                  <td className="py-4">{rec["Room Name"]}</td>
                                  <td className="py-4">₹{rec["Price"].toLocaleString()}</td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      </div>

                      <div className="bg-white/5 border border-white/10 rounded-[2.5rem] p-8 backdrop-blur-xl space-y-6">
                        <div className="flex items-center justify-between">
                          <h3 className="text-2xl font-serif italic text-[#ff4e00]">Dining Records</h3>
                          <button 
                            onClick={() => exportToExcel(diningRecords, "Dining_Records")}
                            className="px-4 py-2 bg-green-600 hover:bg-green-700 text-white rounded-xl text-[10px] uppercase tracking-widest font-bold transition-colors"
                          >
                            Export Excel
                          </button>
                        </div>
                        <div className="max-h-[400px] overflow-y-auto overflow-x-auto">
                          <table className="w-full text-left text-xs">
                            <thead>
                              <tr className="border-b border-white/10 opacity-50">
                                <th className="pb-4 font-medium">Phone</th>
                                <th className="pb-4 font-medium">Date</th>
                                <th className="pb-4 font-medium">Time</th>
                                <th className="pb-4 font-medium">Price</th>
                              </tr>
                            </thead>
                            <tbody className="opacity-80">
                              {diningRecords.map((rec, i) => (
                                <tr key={i} className="border-b border-white/5">
                                  <td className="py-4">{rec["Phone Number"]}</td>
                                  <td className="py-4">{rec["Date"]}</td>
                                  <td className="py-4">{rec["Time"]}</td>
                                  <td className="py-4">₹{rec["Total Price"].toLocaleString()}</td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    </div>
                  </>
                )}
              </motion.div>
            )}

            {activeTab === 'booking' && (
              <motion.div 
                key="booking"
                initial={{ opacity: 0, y: 20 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: -20 }}
                className="flex flex-col gap-8 py-4"
              >
                <div className="flex flex-col gap-2">
                  <div className="flex items-center justify-between">
                    <h2 className="text-4xl font-serif italic text-[#ff4e00]">
                      {selectedRoom ? 'Complete Your Booking' : 'Our accommodation(s)'}
                    </h2>
                    {selectedRoom && (
                      <button 
                        onClick={() => {
                          setSelectedRoom(null);
                          setRoomBookingConfirmed(false);
                        }}
                        className="flex items-center gap-2 text-xs uppercase tracking-widest opacity-60 hover:opacity-100 transition-opacity"
                      >
                        <ChevronLeft size={14} /> Back to Rooms
                      </button>
                    )}
                  </div>
                  <p className="text-sm opacity-50 uppercase tracking-widest">
                    {selectedRoom ? `Finalizing your stay in ${selectedRoom.name}` : 'Find your perfect stay at Varun Beach'}
                  </p>
                </div>

                {!selectedRoom ? (
                  <>
                    {/* Booking Bar */}
                    <div className="bg-white/5 border border-white/10 rounded-[2rem] p-4 backdrop-blur-xl grid grid-cols-1 md:grid-cols-5 gap-4 items-center">
                      <div 
                        className="flex flex-col px-4 border-r border-white/10 cursor-pointer hover:bg-white/5 transition-colors"
                        onClick={(e) => {
                          const input = e.currentTarget.querySelector('input');
                          if (input && 'showPicker' in input) {
                            (input as any).showPicker();
                          } else if (input) {
                            input.focus();
                          }
                        }}
                      >
                        <label className="text-[10px] uppercase tracking-widest opacity-50 mb-1 flex items-center gap-2 pointer-events-none">
                          <Calendar size={10} /> Check-In
                        </label>
                        <input 
                          type="date" 
                          className="bg-transparent border-none outline-none text-sm font-mono text-white w-full [color-scheme:dark]" 
                          value={bookingForm.checkIn}
                          onChange={(e) => setBookingForm({...bookingForm, checkIn: e.target.value})}
                          onClick={(e) => e.stopPropagation()}
                        />
                      </div>
                      <div 
                        className="flex flex-col px-4 border-r border-white/10 cursor-pointer hover:bg-white/5 transition-colors"
                        onClick={(e) => {
                          const input = e.currentTarget.querySelector('input');
                          if (input && 'showPicker' in input) {
                            (input as any).showPicker();
                          } else if (input) {
                            input.focus();
                          }
                        }}
                      >
                        <label className="text-[10px] uppercase tracking-widest opacity-50 mb-1 flex items-center gap-2 pointer-events-none">
                          <Calendar size={10} /> Check-Out
                        </label>
                        <input 
                          type="date" 
                          className="bg-transparent border-none outline-none text-sm font-mono text-white w-full [color-scheme:dark]" 
                          value={bookingForm.checkOut}
                          onChange={(e) => setBookingForm({...bookingForm, checkOut: e.target.value})}
                          onClick={(e) => e.stopPropagation()}
                        />
                      </div>
                      <div className="flex flex-col px-4 border-r border-white/10 relative">
                        <label className="text-[10px] uppercase tracking-widest opacity-50 mb-1 flex items-center gap-2">
                          <Users size={10} /> Guests
                        </label>
                        <div 
                          className="flex items-center justify-between cursor-pointer"
                          onClick={() => setShowGuestPicker(!showGuestPicker)}
                        >
                          <span className="text-sm">{bookingForm.adults} Adults, {bookingForm.children} Children</span>
                          <ChevronDown size={14} className={`opacity-50 transition-transform ${showGuestPicker ? 'rotate-180' : ''}`} />
                        </div>

                        {showGuestPicker && (
                          <motion.div 
                            initial={{ opacity: 0, y: 10 }}
                            animate={{ opacity: 1, y: 0 }}
                            className="absolute top-full left-0 mt-4 w-64 bg-[#1a1a1a] border border-white/10 rounded-2xl p-6 shadow-2xl z-50 space-y-6"
                          >
                            <div className="flex items-center justify-between">
                              <div className="flex items-center gap-3">
                                <div className="w-8 h-8 rounded-lg bg-white/5 flex items-center justify-center">
                                  <User size={16} className="text-[#ff4e00]" />
                                </div>
                                <span className="text-sm font-medium">Adults</span>
                              </div>
                              <div className="flex items-center gap-3">
                                <button 
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    setBookingForm({...bookingForm, adults: Math.max(1, bookingForm.adults - 1)});
                                  }}
                                  className="w-8 h-8 rounded-full border border-white/10 flex items-center justify-center hover:bg-white/5"
                                >
                                  <Minus size={12} />
                                </button>
                                <span className="w-4 text-center text-sm">{bookingForm.adults}</span>
                                <button 
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    setBookingForm({...bookingForm, adults: Math.min(10, bookingForm.adults + 1)});
                                  }}
                                  className="w-8 h-8 rounded-full border border-white/10 flex items-center justify-center hover:bg-white/5"
                                >
                                  <Plus size={12} />
                                </button>
                              </div>
                            </div>

                            <div className="flex items-center justify-between">
                              <div className="flex items-center gap-3">
                                <div className="w-8 h-8 rounded-lg bg-white/5 flex items-center justify-center">
                                  <Baby size={16} className="text-[#ff4e00]" />
                                </div>
                                <span className="text-sm font-medium">Children</span>
                              </div>
                              <div className="flex items-center gap-3">
                                <button 
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    setBookingForm({...bookingForm, children: Math.max(0, bookingForm.children - 1)});
                                  }}
                                  className="w-8 h-8 rounded-full border border-white/10 flex items-center justify-center hover:bg-white/5"
                                >
                                  <Minus size={12} />
                                </button>
                                <span className="w-4 text-center text-sm">{bookingForm.children}</span>
                                <button 
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    setBookingForm({...bookingForm, children: Math.min(10, bookingForm.children + 1)});
                                  }}
                                  className="w-8 h-8 rounded-full border border-white/10 flex items-center justify-center hover:bg-white/5"
                                >
                                  <Plus size={12} />
                                </button>
                              </div>
                            </div>
                            
                            <button 
                              onClick={(e) => {
                                e.stopPropagation();
                                setShowGuestPicker(false);
                              }}
                              className="w-full py-2 bg-[#ff4e00] text-white rounded-xl text-[10px] uppercase tracking-widest font-bold"
                            >
                              Apply
                            </button>
                          </motion.div>
                        )}
                      </div>
                      <div className="flex flex-col px-4 border-r border-white/10">
                        <label className="text-[10px] uppercase tracking-widest opacity-50 mb-1 flex items-center gap-2">
                          <CreditCard size={10} /> Room Type
                        </label>
                        <select 
                          className="bg-transparent border-none outline-none text-sm text-white w-full appearance-none cursor-pointer"
                          value={bookingForm.roomType}
                          onChange={(e) => setBookingForm({...bookingForm, roomType: e.target.value})}
                        >
                          <option value="All" className="bg-[#1a1a1a]">All Types</option>
                          <option value="Luxury" className="bg-[#1a1a1a]">Luxury</option>
                          <option value="Standard" className="bg-[#1a1a1a]">Standard</option>
                          <option value="Simple" className="bg-[#1a1a1a]">Simple</option>
                        </select>
                      </div>
                      <div className="px-4">
                        <button 
                          onClick={handleSeeRates}
                          className="w-full py-4 bg-[#ff4e00] hover:bg-[#ff4e00]/90 text-white rounded-2xl text-xs uppercase tracking-[0.2em] font-bold transition-all shadow-[0_10px_30px_rgba(255,78,0,0.2)]"
                        >
                          See Rates
                        </button>
                      </div>
                    </div>

                    {/* Categories */}
                    <div className="flex gap-8 border-b border-white/10 pb-4">
                      {['All Accommodations', 'Luxury', 'Standard', 'Simple'].map((cat, i) => (
                        <button 
                          key={cat} 
                          onClick={() => {
                            setBookingForm({...bookingForm, roomType: cat === 'All Accommodations' ? 'All' : cat});
                            const filtered = rooms.filter(room => cat === 'All Accommodations' || room.category === cat);
                            setFilteredRooms(filtered);
                          }}
                          className={`text-xs uppercase tracking-widest pb-4 relative transition-all ${
                            (cat === 'All Accommodations' && bookingForm.roomType === 'All') || bookingForm.roomType === cat 
                            ? 'text-[#ff4e00] font-bold' 
                            : 'opacity-40 hover:opacity-100'
                          }`}
                        >
                          {cat}
                          {((cat === 'All Accommodations' && bookingForm.roomType === 'All') || bookingForm.roomType === cat) && (
                            <motion.div layoutId="activeCat" className="absolute bottom-[-1px] left-0 right-0 h-0.5 bg-[#ff4e00]" />
                          )}
                        </button>
                      ))}
                    </div>

                    {/* Room Grid */}
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
                      {filteredRooms.length > 0 ? filteredRooms.map((room) => (
                        <motion.div 
                          key={room.id}
                          whileHover={{ y: -5 }}
                          className="group bg-white/5 border border-white/10 rounded-[2.5rem] overflow-hidden flex flex-col"
                        >
                          <div className="relative aspect-video overflow-hidden">
                            <img src={room.image} alt={room.name} className="w-full h-full object-cover transition-transform duration-700 group-hover:scale-110" referrerPolicy="no-referrer" />
                            <div className="absolute top-6 left-6 flex gap-2">
                              <div className="px-4 py-1.5 bg-black/40 backdrop-blur-md border border-white/10 rounded-full text-[10px] uppercase tracking-widest font-bold">
                                {room.type}
                              </div>
                              <div className="px-4 py-1.5 bg-[#ff4e00]/20 backdrop-blur-md border border-[#ff4e00]/30 rounded-full text-[10px] uppercase tracking-widest font-bold text-[#ff4e00]">
                                {room.category}
                              </div>
                            </div>
                            <div className="absolute bottom-6 right-6 flex gap-2">
                              <button className="w-10 h-10 rounded-full bg-white/10 backdrop-blur-md border border-white/20 flex items-center justify-center hover:bg-[#ff4e00] transition-colors">
                                <ChevronLeft size={16} />
                              </button>
                              <button className="w-10 h-10 rounded-full bg-white/10 backdrop-blur-md border border-white/20 flex items-center justify-center hover:bg-[#ff4e00] transition-colors">
                                <ChevronRight size={16} />
                              </button>
                            </div>
                          </div>
                          <div className="p-8 space-y-4">
                            <div className="flex justify-between items-start">
                              <h3 className="text-xl font-medium leading-tight">{room.name}</h3>
                              <div className="text-right">
                                <div className="text-[10px] uppercase tracking-widest opacity-40 mb-1">Starting from</div>
                                <div className="text-2xl font-serif italic text-[#ff4e00]">₹{room.price.toLocaleString()}</div>
                              </div>
                            </div>
                            <div className="flex gap-6 text-[10px] uppercase tracking-widest opacity-50">
                              <span className="flex items-center gap-2"><Users size={12} /> {room.guests} Adults</span>
                              <span className="flex items-center gap-2"><MapPin size={12} /> {room.size}</span>
                            </div>
                            <div className="flex gap-4">
                              <button className="flex-1 py-4 border border-white/10 hover:bg-white/5 text-white rounded-2xl text-[10px] uppercase tracking-[0.2em] font-bold transition-all">
                                View Details
                              </button>
                              <button 
                                onClick={() => setSelectedRoom(room)}
                                className="flex-1 py-4 bg-[#ff4e00] hover:bg-[#ff4e00]/90 text-white rounded-2xl text-[10px] uppercase tracking-[0.2em] font-bold transition-all shadow-[0_10px_20px_rgba(255,78,0,0.2)]"
                              >
                                Book Now
                              </button>
                            </div>
                          </div>
                        </motion.div>
                      )) : (
                        <div className="col-span-full py-20 text-center opacity-50 italic">
                          No rooms found matching your criteria. Try adjusting your filters.
                        </div>
                      )}
                    </div>
                  </>
                ) : (
                  <motion.div 
                    initial={{ opacity: 0, scale: 0.95 }}
                    animate={{ opacity: 1, scale: 1 }}
                    className="bg-white/5 border border-white/10 rounded-[2.5rem] p-8 backdrop-blur-xl"
                  >
                    {roomBookingConfirmed ? (
                      <div className="py-20 text-center space-y-6">
                        <div className="w-24 h-24 rounded-full bg-green-500/20 flex items-center justify-center mx-auto border border-green-500/30">
                          <Check size={40} className="text-green-500" />
                        </div>
                        <div className="space-y-2">
                          <h3 className="text-4xl font-serif italic text-green-500">Booking Confirmed</h3>
                          <p className="text-sm opacity-60 uppercase tracking-widest">Your stay at Varun Beach has been secured.</p>
                        </div>
                        <div className="max-w-xs mx-auto pt-8">
                          <button 
                            onClick={() => {
                              setSelectedRoom(null);
                              setRoomBookingConfirmed(false);
                            }}
                            className="w-full py-4 bg-white/10 hover:bg-white/20 rounded-2xl text-[10px] uppercase tracking-widest font-bold transition-colors"
                          >
                            Back to Accommodations
                          </button>
                        </div>
                      </div>
                    ) : (
                      <div className="grid grid-cols-1 lg:grid-cols-2 gap-12">
                        {/* Left: Booking Details & Bill */}
                        <div className="space-y-8">
                          <div className="flex items-center gap-6">
                            <div className="w-32 h-24 rounded-2xl overflow-hidden border border-white/10">
                              <img src={selectedRoom.image} alt={selectedRoom.name} className="w-full h-full object-cover" />
                            </div>
                            <div>
                              <h4 className="text-2xl font-serif italic text-[#ff4e00]">{selectedRoom.name}</h4>
                              <p className="text-xs opacity-50 uppercase tracking-widest">{selectedRoom.category} • {selectedRoom.type}</p>
                            </div>
                          </div>

                          <div className="space-y-4">
                            <h5 className="text-xs uppercase tracking-widest font-bold opacity-40">Bill Summary</h5>
                            <div className="space-y-3">
                              <div className="flex justify-between text-sm">
                                <span className="opacity-60">Room Rate (per night)</span>
                                <span className="font-mono">₹{selectedRoom.price.toLocaleString()}</span>
                              </div>
                              <div className="flex justify-between text-sm">
                                <span className="opacity-60">GST (18%)</span>
                                <span className="font-mono">₹{(selectedRoom.price * 0.18).toLocaleString()}</span>
                              </div>
                              <div className="pt-4 border-t border-white/10 flex justify-between text-2xl font-serif italic text-[#ff4e00]">
                                <span>Total Amount</span>
                                <span className="font-mono">₹{(selectedRoom.price * 1.18).toLocaleString()}</span>
                              </div>
                            </div>
                          </div>

                          <div className="bg-white/5 rounded-2xl p-6 border border-white/10 space-y-4">
                            <h5 className="text-[10px] uppercase tracking-widest font-bold opacity-40">Stay Details</h5>
                            <div className="grid grid-cols-2 gap-6">
                              <div>
                                <div className="text-[10px] uppercase tracking-widest opacity-40 mb-1">Check-In</div>
                                <div className="text-sm font-mono">{bookingForm.checkIn}</div>
                              </div>
                              <div>
                                <div className="text-[10px] uppercase tracking-widest opacity-40 mb-1">Check-Out</div>
                                <div className="text-sm font-mono">{bookingForm.checkOut}</div>
                              </div>
                              <div>
                                <div className="text-[10px] uppercase tracking-widest opacity-40 mb-1">Guests</div>
                                <div className="text-sm">{bookingForm.adults} Adults, {bookingForm.children} Children</div>
                              </div>
                            </div>
                          </div>
                        </div>

                        {/* Right: Guest Information Form */}
                        <div className="space-y-8">
                          <h3 className="text-2xl font-serif italic text-[#ff4e00]">Guest Information</h3>
                          <div className="space-y-6">
                            <div className="space-y-2">
                              <label className="text-[10px] uppercase tracking-widest opacity-50">Email Address (Required)</label>
                              <input 
                                type="email" 
                                placeholder="Enter your email"
                                className="w-full bg-white/5 border border-white/10 rounded-xl px-4 py-3 outline-none focus:border-[#ff4e00] transition-colors font-mono"
                                value={roomBookingForm.email}
                                onChange={(e) => setRoomBookingForm({...roomBookingForm, email: e.target.value})}
                              />
                            </div>
                            <div className="space-y-2">
                              <label className="text-[10px] uppercase tracking-widest opacity-50">Phone Number (10 Digits Required)</label>
                              <input 
                                type="tel" 
                                maxLength={10}
                                placeholder="Enter 10-digit phone number"
                                className="w-full bg-white/5 border border-white/10 rounded-xl px-4 py-3 outline-none focus:border-[#ff4e00] transition-colors font-mono"
                                value={roomBookingForm.phone}
                                onChange={(e) => setRoomBookingForm({...roomBookingForm, phone: e.target.value.replace(/\D/g, '')})}
                              />
                            </div>
                            
                            <div className="pt-8">
                              <button 
                                onClick={handleRoomBooking}
                                disabled={!roomBookingForm.email.includes('@') || roomBookingForm.phone.length !== 10}
                                className={`w-full py-5 rounded-2xl text-xs uppercase tracking-[0.2em] font-bold transition-all ${
                                  roomBookingForm.email.includes('@') && roomBookingForm.phone.length === 10
                                  ? 'bg-[#ff4e00] hover:bg-[#ff4e00]/90 text-white shadow-[0_20px_40px_rgba(255,78,0,0.3)]'
                                  : 'bg-white/5 text-white/20 cursor-not-allowed border border-white/5'
                                }`}
                              >
                                {roomBookingForm.email.includes('@') && roomBookingForm.phone.length === 10 
                                  ? 'Confirm Booking' 
                                  : 'Enter Details to Confirm'}
                              </button>
                              <p className="text-[10px] text-center opacity-40 mt-4 uppercase tracking-widest">
                                Email and 10-digit phone number are mandatory.
                              </p>
                            </div>
                          </div>
                        </div>
                      </div>
                    )}
                  </motion.div>
                )}
              </motion.div>
            )}
          </AnimatePresence>
        </div>

        {/* Footer */}
        <footer className="mt-auto pt-12 border-t border-white/5 flex flex-col md:flex-row justify-between items-center gap-4">
          <div className="flex items-center gap-6">
            <div className="flex items-center gap-2">
              <Hotel size={14} className="opacity-40" />
              <span className="text-[10px] uppercase tracking-widest opacity-40 font-semibold">Room Reservations</span>
            </div>
            <div className="flex items-center gap-2">
              <Utensils size={14} className="opacity-40" />
              <span className="text-[10px] uppercase tracking-widest opacity-40 font-semibold">Zaffran Dining</span>
            </div>
          </div>
          <div className="text-[10px] uppercase tracking-[0.2em] opacity-30">
            Powered by Gemini 2.5 Flash Native Audio
          </div>
        </footer>
      </main>
    </div>
  );
}
